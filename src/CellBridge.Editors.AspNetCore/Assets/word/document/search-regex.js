import { blockText } from './blocks.js';

// This function runs in a dedicated worker. Keep it self-contained so the
// bundled editor can use it without a separate script URL or module imports.
function scan({ query, matchCase, blocks }) {
    let pattern;
    try {
        pattern = new RegExp(query, matchCase ? 'gu' : 'giu');
    } catch {
        return { error: 'Invalid regular expression.' };
    }
    const matches = [];
    let remaining = 2_000_000;
    const empty = { error: 'The expression must not match empty text.' };
    if (pattern.test('')) return empty;
    for (const { text, pos, readOnly } of blocks) {
        for (const match of text.matchAll(pattern)) {
            if (!match[0].length) return empty;
            if (matches.length >= 2000) return { error: 'More than 2,000 matches. Narrow the expression.' };
            const offset = match.index;
            const end = offset + match[0].length;
            if (readOnly) {
                matches.push({ from: pos, to: pos + 1, readOnly, offset, end });
                continue;
            }
            // Lookarounds can capture text far beyond the matched range.
            for (const capture of match) remaining -= capture?.length ?? 0;
            if (remaining < 0) return { error: 'Too much captured text. Narrow the expression.' };
            matches.push({
                from: pos + 1 + offset, to: pos + 1 + end,
                captures: Array.from(match), groups: match.groups,
            });
        }
    }
    return { matches };
}

export function searchRegex(doc, { query, matchCase }, complete) {
    // Even one RegExp.exec can take unbounded time. Never retry on the UI
    // thread if a browser policy prevents creation of the worker.
    let worker;
    let timer;
    function cancel() {
        clearTimeout(timer);
        worker?.terminate();
    }
    function start() {
        if (query.length > 256) return complete({ error: 'Use at most 256 characters in a regular expression.' });
        const blocks = [];
        let remaining = 2_000_000;
        for (let index = 0, pos = 0; index < doc.childCount; index++) {
            const block = doc.child(index);
            const text = blockText(block);
            remaining -= text.length + 1;
            if (remaining < 0) return complete({ error: 'Document too large for regular expression search.' });
            if (text) blocks.push({ text, pos, readOnly: !block.isTextblock });
            pos += block.nodeSize;
        }
        const unavailable = { error: 'Regular expression search is unavailable in this browser.' };
        let url;
        try {
            const source = 'self.onmessage = event => self.postMessage((' + scan.toString() + ')(event.data));';
            url = URL.createObjectURL(new Blob([source], { type: 'text/javascript' }));
            worker = new Worker(url);
            worker.onmessage = event => complete(event.data);
            worker.onerror = () => complete(unavailable);
            worker.postMessage({ query, matchCase, blocks });
            timer = setTimeout(() => complete({ error: 'Search timed out. Simplify the expression.' }), 750);
        } catch {
            complete(unavailable);
        } finally {
            if (url) URL.revokeObjectURL(url);
        }
    }
    // Coalesce typing before copying document text to a new worker.
    timer = setTimeout(start, 80);
    return cancel;
}

export function expandReplacement(template, { captures, groups }, remaining) {
    // Bound the expansion before building a potentially huge string, e.g.
    // when the same long capture is referenced hundreds of times.
    if (template.length > 4096) return null;
    let budget = remaining;
    const value = template.replace(/\$(\$|&|\d{1,2}|<[^<>]*>)/g, (token, key) => {
        let part = token;
        if (key === '$') part = '$';
        else if (key === '&') part = captures[0];
        else if (key.startsWith('<')) {
            const name = key.slice(1, -1);
            if (groups && Object.hasOwn(groups, name)) part = groups[name] ?? '';
        } else if (+key > 0 && +key < captures.length) part = captures[+key] ?? '';
        else if (key.length === 2 && +key[0] > 0 && +key[0] < captures.length) {
            part = (captures[+key[0]] ?? '') + key[1];
        }
        budget -= part.length;
        return budget < 0 ? '' : part;
    });
    return budget < 0 || value.length > remaining ? null : value;
}
