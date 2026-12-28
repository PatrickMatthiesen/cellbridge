import { Decoration, DecorationSet, Plugin } from './word-engine.js';

const rgb = value => /^#[0-9a-f]{6}$/i.test(value);
const fontFallbacks = new Map([
    ['calibri', 'Carlito, Arial, sans-serif'], ['cambria', 'Caladea, "Times New Roman", serif'],
    ['aptos', 'Calibri, Carlito, Arial, sans-serif'],
]);

export function paragraphStyle(layout) {
    if (!layout) return '';
    const css = [];
    function points(name, value) {
        if (Number.isFinite(value)) css.push(`${name}:${value}pt`);
    }
    function border(side, value) {
        if (!value || !rgb(value.color) || !Number.isFinite(value.width)) return;
        css.push(`border-${side}:${value.width}pt solid ${value.color}`);
        points('padding-' + side, value.space);
    }
    points('margin-top', layout.before);
    points('margin-right', layout.right);
    points('margin-bottom', layout.after);
    points('margin-left', layout.left);
    points('text-indent', layout.firstLine);
    points('--word-tab-stop', layout.dotLeader);
    points('font-size', layout.size);
    if (rgb(layout.fill)) css.push('background-color:' + layout.fill);
    if (rgb(layout.color)) css.push('color:' + layout.color);
    if (layout.bold) css.push('font-weight:700');
    if (layout.italic) css.push('font-style:italic');
    if (layout.keepNext != null) css.push('break-after:' + (layout.keepNext ? 'avoid' : 'auto'));
    if (layout.keepLines != null) css.push('break-inside:' + (layout.keepLines ? 'avoid' : 'auto'));
    if (layout.font) {
        const fallback = fontFallbacks.get(layout.font.toLowerCase());
        css.push('font-family:' + JSON.stringify(layout.font) + (fallback ? ', ' + fallback : ''));
    }
    if (Number.isFinite(layout.lineHeight)) css.push('line-height:' + 1.15 * layout.lineHeight);
    points('line-height', layout.exactLineHeight);
    if (Number.isFinite(layout.minimumLineHeight)) {
        css.push(`line-height:max(1.15em, ${layout.minimumLineHeight}pt)`);
    }
    border('top', layout.top);
    border('bottom', layout.bottom);
    border('left', layout.leftBorder);
    return css.join(';');
}

export function pictureDOM(picture) {
    return ['img', {
        alt: picture.alt, src: picture.dataUrl,
        'aria-description': picture.name && picture.name !== picture.alt ? picture.name : null,
        style: `width:${picture.width}pt;max-width:100%;height:auto;aspect-ratio:${picture.width}/${picture.height};vertical-align:bottom`,
    }];
}

function columnCount(page) {
    return page?.columns === 2 || page?.columns === 3 ? page.columns : 1;
}

export function setPageSize(page) {
    const root = document.documentElement.style;
    const columns = columnCount(page);
    document.documentElement.classList.toggle('word-multicolumn', columns > 1);
    if (columns > 1) root.setProperty('--page-columns', String(columns));
    else root.removeProperty('--page-columns');
    // Reserve a line for a visible story outside a narrow margin. Leave room
    // for body text even when both distances approach 40% of a small page.
    function storySpace(lines, firstLines, distance) {
        if (!lines?.length && !(page?.differentFirstPage && firstLines?.length)) return;
        return Math.min(page.height * .45, distance + 15);
    }
    for (const [name, value] of Object.entries({
        width: page?.width, height: page?.height, top: page?.top, bottom: page?.bottom,
        left: page?.left, right: page?.right, header: page?.headerDistance, footer: page?.footerDistance,
        'column-gap': columns > 1 ? Math.max(0, Math.min(144, page.columnGap ?? 36)) : null,
        'header-space': storySpace(page?.header, page?.firstHeader, page?.headerDistance),
        'footer-space': storySpace(page?.footer, page?.firstFooter, page?.footerDistance),
    })) {
        if (Number.isFinite(value)) root.setProperty('--page-' + name, value + 'pt');
        else root.removeProperty('--page-' + name);
    }
}

const pageGutter = 20;
const geometryTolerance = 0.1;
const pointsToPixels = 96 / 72;
const repeatedHeaderBudget = 16_000;
const rowMeasurementBudget = 24_000;
const rowContinuationBudget = 256;
const heading = /^H[1-3]$/;
const tableBreaks = new WeakMap();
const tableSplits = new WeakMap();
const tableFurniture = '.word-table-gap, .word-repeated-header';
const rootGeometryProperties = ['zoom', '--zoom', '--page-width', '--page-height', '--page-top',
    '--page-bottom', '--page-left', '--page-right', '--page-header', '--page-footer',
    '--page-header-space', '--page-footer-space', '--page-columns', '--page-column-gap'];

export function paragraphBreakBefore({ settings, layout }) {
    return settings?.pageBreakBefore ?? (layout?.paragraph?.inherited ?? layout?.paragraph)?.breakBefore ?? false;
}

function explicitBreak(node, pos) {
    return Boolean(node.attrs.layout?.pageBreak || pos && paragraphBreakBefore(node.attrs));
}

function hasDotLeader(node) {
    return node.isTextblock && node.attrs.layout?.paragraph?.dotLeader > 0 && node.textContent.endsWith('\t');
}

function editedTextblock(tr) {
    let pos;
    for (const [index, step] of tr.steps.entries()) {
        const { from, to, slice, mark, gapFrom } = step;
        // The document guard may append origin marks to newly typed text.
        if (!Number.isInteger(from) || !Number.isInteger(to)) return;
        if (!mark && (!slice || gapFrom !== undefined || slice.openStart || slice.openEnd ||
            !slice.content.content.every(node => node.isText))) return;
        const doc = tr.docs[index];
        const start = doc.resolve(from);
        if (start.depth !== 1 || !start.parent.isTextblock || !start.sameParent(doc.resolve(to))) return;
        if (pos !== undefined && pos !== start.before()) return;
        pos = start.before();
    }
    if (hasDotLeader(tr.before.nodeAt(pos)) === hasDotLeader(tr.doc.nodeAt(pos))) return pos;
}

function pageDecorations(doc, automatic = new Set()) {
    const widgets = [];
    const positions = [];
    doc.forEach((node, pos) => {
        if (hasDotLeader(node)) {
            widgets.push(Decoration.node(pos, pos + node.nodeSize, { class: 'word-dot-leader' }));
        }
        if (!explicitBreak(node, pos) && !automatic.has(pos)) return;
        positions.push(pos);
        widgets.push(Decoration.widget(pos, () => {
            const gap = document.createElement('div');
            gap.className = 'word-page-gap';
            gap.setAttribute('aria-hidden', 'true');
            return gap;
        }, { side: -1, key: 'page-' + (node.attrs.key ?? pos), ignoreSelection: true }));
    });
    return { automatic, positions, decorations: DecorationSet.create(doc, widgets) };
}

function sourceRows(container) {
    return Array.from(container.rows).filter(row => !row.matches(tableFurniture));
}

function textNodes(element) {
    const walker = element.ownerDocument.createTreeWalker(element, NodeFilter.SHOW_TEXT);
    const nodes = [];
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        if (node.length) nodes.push(node);
    }
    return nodes;
}

function lineBreaks(paragraph, index, top, zoom, budget) {
    const style = getComputedStyle(paragraph);
    const lineHeight = parseFloat(style.lineHeight);
    const range = paragraph.ownerDocument.createRange();
    if (!(lineHeight > 0) || !range.getClientRects || paragraph.style.backgroundColor || paragraph.style.breakInside === 'avoid' ||
        ['Top', 'Right', 'Bottom', 'Left'].some(side => parseFloat(style['border' + side + 'Width']) > 0)) return null;
    const origin = top + (parseFloat(style.paddingTop) || 0) + (parseFloat(style.borderTopWidth) || 0);
    const points = [];
    const tolerance = Math.min(2, lineHeight / 4);
    let firstCenter, lastCenter, offset = 0;
    const center = rect => (rect.top + rect.bottom) / (2 * zoom);
    for (const text of textNodes(paragraph)) {
        if (--budget.measurements < 0) return null;
        const base = offset;
        // Pagination needs every line's height, but only the first character of
        // lines that actually continue on a new page. Resolve those before any
        // split replaces text nodes or restores the previous page furniture.
        function lineOffset(threshold) {
            let low = 0, high = text.length - 1;
            while (low < high) {
                if (--budget.measurements < 0) return null;
                const mid = (low + high) >>> 1;
                range.setStart(text, mid);
                range.setEnd(text, mid + 1);
                if (center(range.getBoundingClientRect()) < threshold) low = mid + 1;
                else high = mid;
            }
            // A range inside a surrogate pair can report the rectangle of the whole glyph.
            if (low && text.data.charCodeAt(low) >= 0xDC00 && text.data.charCodeAt(low) <= 0xDFFF &&
                text.data.codePointAt(low - 1) > 0xFFFF) low--;
            return base + low;
        }
        range.selectNodeContents(text);
        for (const rect of range.getClientRects()) {
            if (--budget.measurements < 0) return null;
            const middle = center(rect);
            firstCenter ??= middle;
            lastCenter ??= middle;
            if (rect.height / zoom > lineHeight + 2) return null;
            if (Math.abs(middle - lastCenter) <= tolerance) continue;
            // Mixed baselines or line heights can make a text rectangle straddle the cut.
            if (Math.abs(middle - lastCenter - lineHeight) > tolerance) return null;
            const threshold = (lastCenter + middle) / 2;
            const y = origin + middle - firstCenter;
            points.push({ paragraph: index, lineOffset, threshold, before: y, top: y });
            lastCenter = middle;
        }
        offset += text.length;
    }
    return points;
}

function measureRow(row, rowTop, zoom, limit, bodyHeight, budget) {
    const cells = [];
    for (const cell of row.cells) {
        const paragraphs = Array.from(cell.children).filter(child => !child.matches('.word-row-extension'));
        if (--budget.measurements < 0 ||
            cell.querySelector(':not(p, h1, h2, h3, blockquote, span, strong, em, u, s)')) return null;
        const style = getComputedStyle(cell);
        const points = [];
        let bottom = 0;
        for (const [index, paragraph] of paragraphs.entries()) {
            if (--budget.measurements < 0) return null;
            const rect = paragraph.getBoundingClientRect();
            const top = (rect.top - rowTop) / zoom;
            if ((rect.height <= 0 && paragraph.textContent) || top + geometryTolerance < bottom) return null;
            points.push({ paragraph: index, offset: 0, before: bottom, top });
            if (rect.height / zoom > limit) {
                const lines = lineBreaks(paragraph, index, top, zoom, budget);
                if (lines?.length) points.push(...lines);
                else if (rect.height / zoom > bodyHeight) return null;
            }
            bottom = (rect.bottom - rowTop) / zoom;
        }
        const last = paragraphs.at(-1);
        const end = last ? bottom + Math.max(0, parseFloat(getComputedStyle(last).marginBottom) || 0) +
            (parseFloat(style.paddingBottom) || 0) + (parseFloat(style.borderBottomWidth) || 0) / 2 : 0;
        cells.push({ points, end });
    }
    return cells;
}

function measureMergedRows(first, end, rows, bounds, zoom, budget) {
    const origin = bounds(first).top;
    const relative = value => (value - origin) / zoom;
    const range = rows[first].ownerDocument.createRange();
    if (!range.getClientRects) return null;
    const measured = [];
    for (let index = first; index < end; index++) {
        const { top, bottom } = bounds(index);
        const cells = [];
        for (const [column, cell] of Array.from(rows[index].cells).entries()) {
            if (--budget.measurements < 0 ||
                cell.rowSpan > 1 && cell.querySelector(':not(p, h1, h2, h3, blockquote, span, strong, em, u, s)')) return null;
            const anchor = cell.firstElementChild;
            if (!anchor) continue;
            let before = Infinity, after = -Infinity, anchorTop;
            for (const paragraph of cell.children) {
                if (--budget.measurements < 0) return null;
                range.selectNodeContents(paragraph);
                const paragraphRect = paragraph.getBoundingClientRect();
                if (paragraph === anchor) anchorTop = relative(paragraphRect.top);
                for (const rect of [paragraphRect, ...range.getClientRects()]) {
                    if (--budget.measurements < 0) return null;
                    if (!rect.height) continue;
                    before = Math.min(before, relative(rect.top));
                    after = Math.max(after, relative(rect.bottom));
                }
            }
            const cellEnd = Math.min(index + cell.rowSpan, end) - 1;
            if (before + geometryTolerance < relative(top) || after > relative(bounds(cellEnd).bottom) + geometryTolerance) return null;
            cells.push({ column, anchor: anchorTop,
                before, after, width: cell.getBoundingClientRect().width / zoom, end: cellEnd - first });
        }
        measured.push({ top: relative(top), height: (bottom - top) / zoom, cells });
    }

    // Keep each merged cell's content together, even if its box spans several pages.
    const blocked = new Set();
    for (const [index, row] of measured.entries()) {
        for (const cell of row.cells) {
            for (let boundary = index + 1; boundary <= cell.end; boundary++) {
                if (--budget.measurements < 0) return null;
                const top = measured[boundary].top;
                if (cell.before < top - geometryTolerance && cell.after > top + geometryTolerance) blocked.add(boundary);
            }
        }
    }
    const boundaries = [];
    for (let index = 1; index < measured.length; index++) {
        if (measured[index - 1].height > geometryTolerance && !blocked.has(index)) boundaries.push(index);
    }
    return boundaries.length ? { rows: measured, boundaries } : null;
}

function measureTable(table, block, offset, zoom, bodyHeight) {
    const rows = sourceRows(table);
    if (!rows.length || rows.length === 1 && block.bottom - block.top <= bodyHeight + geometryTolerance) return [{ ...block }];
    const headerRows = table.tHead ? sourceRows(table.tHead) : [];
    const headers = headerRows.length;
    const bounds = [];
    const rowRect = index => bounds[index] ??= rows[index].getBoundingClientRect();
    const rowTop = index => (rowRect(index).top - offset) / zoom;
    const rowBottom = index => (rowRect(index).bottom - offset) / zoom;
    const headerHeight = headers ? rowBottom(headers - 1) - rowTop(0) : 0;
    const keepHeaders = headers > 0 && headerHeight <= bodyHeight + geometryTolerance;
    const headerCost = keepHeaders ? headerRows.reduce((cost, row) =>
        cost + 1 + row.querySelectorAll('*').length + Math.ceil(row.textContent.length / 64), 0) : 0;
    const groups = [];
    for (let first = 0, end; first < rows.length; first = end) {
        end = first === 0 && keepHeaders ? headers : first + 1;
        // Follow overlapping row spans until all cells above the break end.
        for (let index = first; index < end; index++) {
            for (const cell of rows[index].cells) {
                end = Math.min(rows.length, Math.max(end, index + cell.rowSpan));
            }
        }
        const bottom = end === rows.length ? block.bottom : rowBottom(end - 1);
        if (keepHeaders && first === headers && bottom - block.top <= bodyHeight + geometryTolerance) {
            // Keep the original headings with a body row when they fit on a page.
            groups[0].bottom = bottom;
        } else if (first === 0) {
            groups.push({ ...block, bottom });
        } else {
            groups.push({ pos: block.pos, row: rows[first], index: first, table,
                top: rowTop(first), bottom, headerHeight: keepHeaders ? headerHeight : 0, headerCost });
        }
        const group = groups.at(-1);
        const row = rows[first];
        if (bodyHeight <= 0 || group.bottom - group.top <= bodyHeight + geometryTolerance) continue;
        const rowOffset = rowTop(first) - group.top;
        if (end === first + 1 && !row.hasAttribute('data-word-cant-split')) {
            group.splitCandidate = row;
            group.measureSplit = budget => {
                const top = row.getBoundingClientRect().top;
                const cells = measureRow(row, top, zoom, bodyHeight - (group.headerHeight || 0), bodyHeight, budget);
                if (cells) return { table, row, index: first, top: group.top + rowOffset, cells };
            };
        } else if (end > first + 1 && first >= headers) {
            group.measureSplit = (budget, unsafe) => {
                if (!unsafe || unsafe.has(row)) return;
                const current = [];
                const bounds = index => current[index] ??= rows[index].getBoundingClientRect();
                const merged = measureMergedRows(first, end, rows, bounds, zoom, budget);
                if (merged) return { table, row, index: first, top: group.top + rowOffset, merged };
            };
        }
    }
    return groups;
}

function pageGeometry(root, page) {
    const style = getComputedStyle(root);
    return {
        height: (page?.height ?? 792) * pointsToPixels,
        top: parseFloat(style.paddingTop) || 0,
        bottom: parseFloat(style.paddingBottom) || 0,
        columns: columnCount(page),
    };
}

function measureBlocks(eachBlock, zoom, bounds) {
    const blocks = [];
    const tables = [];
    const viewing = document.body.dataset.mode === 'viewing';
    eachBlock((node, pos, dom) => {
        const rect = dom.getBoundingClientRect();
        const block = {
            dom, pos, width: rect.width, height: rect.height,
            top: (rect.top - bounds.top) / zoom, bottom: (rect.bottom - bounds.top) / zoom,
            forced: explicitBreak(node, pos), marker: Boolean(node.attrs.layout?.pageBreak),
            // Body paragraphs are already measured as whole blocks. An explicit
            // keepNext switch also overrides the fallback for built-in headings.
            keepNext: (node.attrs.layout?.paragraph?.keepNext ?? heading.test(dom.tagName)) ||
                viewing && dom.hasAttribute('data-deleted-break'),
        };
        const table = node.attrs.layout?.table && dom.firstElementChild;
        if (table?.classList.contains('word-table')) {
            tables.push(table);
            block.tableElement = table;
        }
        blocks.push(block);
    });
    return { blocks, tables, width: bounds.width, height: bounds.height };
}

function paginateFlow(flow, geometry, origin, zoom, unsafe) {
    const bodyHeight = geometry.height - geometry.top - geometry.bottom;
    const blocks = [];
    const candidates = new Set();
    for (const block of flow.blocks) {
        const table = block.tableElement;
        // Row spacers cannot separate column sets. Keep tables intact there.
        if (!table || geometry.columns > 1) {
            blocks.push(block);
            continue;
        }
        const groups = () => {
            if (!block.rows && origin !== undefined) block.rows = measureTable(table, block, origin, zoom, bodyHeight);
            return block.rows;
        };
        if (block.bottom - block.top <= bodyHeight + geometryTolerance &&
            !tableBreaks.has(table) && !tableSplits.has(table) && !block.keepNext) {
            // An intact table only needs row bounds if it crosses a page.
            blocks.push({ ...block, groups });
        } else {
            const rows = groups();
            if (!rows || origin === undefined && rows.some(row => row.measureSplit)) return null;
            for (const row of rows) {
                if (row.splitCandidate) candidates.add(row.splitCandidate);
                blocks.push(row);
            }
        }
    }
    // Top-align every candidate before measuring any cell content. Alternating
    // the class change and the paragraph reads forces layout once per tall row.
    for (const row of candidates) row.classList.add('word-split-row');
    const layout = paginate(blocks, geometry, unsafe);
    for (const split of layout?.splits ?? []) candidates.delete(split.row);
    for (const row of candidates) row.classList.remove('word-split-row');
    return layout;
}

// Text edits leave margins and break rules intact. In natural flow a verified
// height change translates the suffix, including any measured table rows.
// Remap the prefix too, since earlier typing may have changed document offsets.
function shiftBlocks(blocks, doc, editedPos, delta) {
    let shift = 0;
    doc.forEach((node, pos, index) => {
        const block = blocks[index];
        block.pos = pos;
        block.top += shift;
        for (const row of block.rows ?? []) {
            row.pos = pos;
            row.top += shift;
            row.bottom += shift;
        }
        if (pos === editedPos) shift = delta;
        block.bottom += shift;
    });
}

export function contentsIndent(level) {
    return 12 * Math.min(6, Math.max(0, (level ?? 1) - 1));
}

// Cached PAGEREF values must follow the document's paper size. The editing
// surface can be narrower on a phone, or when the review sidebar is open.
// Measure the proposed list too, since adding entries can move later headings.
export function contentsPageNumbers(view, page, targets, existing, proposed, headingLevel) {
    if (!view.dom.getBoundingClientRect().width) return;
    const paper = document.createElement('div');
    paper.className = 'paper word-measuring word-contents-measure';
    paper.inert = true;
    const root = document.createElement('div');
    root.className = 'ProseMirror';
    paper.append(root);
    const replaced = new Set(existing.map(row => row.key));
    const templates = new Map();
    const levels = new Map();
    if (proposed) {
        const links = new Map(existing.map(row => [row.key, row.target]));
        view.state.doc.forEach((node, pos) => {
            const key = node.attrs.key;
            if (links.has(key)) templates.set(links.get(key), { dom: view.nodeDOM(pos), node });
            if (targets.has(key)) levels.set(key, headingLevel(node));
        });
    }
    const rows = [];
    const tablePositions = new Map();
    const add = (node, dom) => {
        if (node.attrs.layout?.table) tablePositions.set(dom.firstElementChild, rows.length);
        rows.push({ node, dom });
        root.append(dom);
    };
    const addContents = (template, model) => {
        for (const entry of proposed) {
            // Match the native rows and level changes in WriteContentsIndent.
            const prior = templates.get(entry.target);
            const dom = (prior?.dom ?? template)?.cloneNode(false) ?? document.createElement('p');
            if (!prior || entry.refreshLevel) dom.style.marginLeft = contentsIndent(levels.get(entry.target)) + 'pt';
            const link = document.createElement('span');
            link.className = 'word-contents-link';
            const label = document.createElement('span');
            label.textContent = entry.text;
            const tab = document.createElement('span');
            tab.className = 'word-contents-tab';
            const number = document.createElement('span');
            number.textContent = entry.page ?? 1;
            link.append(label, tab, number);
            dom.append(link);
            add(prior?.node ?? model ?? { attrs: {} }, dom);
        }
    };
    if (proposed && !existing.length) addContents();
    view.state.doc.forEach((node, pos) => {
        const dom = view.nodeDOM(pos);
        if (proposed && replaced.has(node.attrs.key)) {
            if (node.attrs.key === existing[0].key) addContents(dom, node);
        } else add(node, dom.cloneNode(true));
    });
    for (const el of root.querySelectorAll('[id]')) el.removeAttribute('id');
    document.body.append(paper);
    try {
        const geometry = pageGeometry(root, page);
        const eachBlock = callback => rows.forEach(({ node, dom }, index) => callback(node, index, dom));
        const bounds = root.getBoundingClientRect();
        const measured = measureBlocks(eachBlock, 1, bounds);
        const { gaps, splits } = paginateFlow(measured, geometry, bounds.top, 1, new Set());
        const breaks = new Map();
        const advance = (index, count) => breaks.set(index, (breaks.get(index) ?? 0) + count);
        for (const gap of gaps) advance(gap.block.pos, 1);
        for (const split of splits) advance(tablePositions.get(split.table), split.plan.cuts.length);
        let current = 1;
        const pages = new Map();
        rows.forEach(({ node }, index) => {
            current += breaks.get(index) ?? 0;
            if (targets.has(node.attrs.key)) pages.set(node.attrs.key, current);
        });
        return pages;
    } finally {
        paper.remove();
    }
}

function planRow(block, available, height, margins, headerBudget, continuationBudget, repeatHeaders) {
    const { split, headerHeight = 0, headerCost = 0 } = block;
    const cells = split.cells.map(({ points, end }) => ({ points, end, next: 0, shift: 0, parts: [] }));
    const cuts = [];
    const naturalHeight = block.bottom - split.top;
    let limit = available;
    let end = naturalHeight;
    do {
        if (cuts.length >= continuationBudget) return null;
        const nextPage = limit + margins + pageGutter;
        const repeat = repeatHeaders && headerHeight > 0 && headerCost <= headerBudget;
        let progress = false;
        for (const cell of cells) {
            if (cell.end + cell.shift <= limit + geometryTolerance) continue;
            const start = cell.next;
            while (cell.next < cell.points.length &&
                cell.points[cell.next].before + cell.shift <= limit + geometryTolerance) cell.next++;
            if (cell.next === start) return null;
            const point = cell.points[cell.next - 1];
            const shift = nextPage + (repeat ? headerHeight : 0) - point.top;
            if (shift <= cell.shift) return null;
            cell.parts.push({ point, shift });
            cell.shift = shift;
            progress ||= cell.next > 1;
        }
        if (!progress) return null;
        if (repeat) headerBudget -= headerCost;
        cuts.push({ top: limit, height: margins + pageGutter, headerHeight: repeat ? headerHeight : 0 });
        limit += height + pageGutter;
        end = Math.max(naturalHeight, ...cells.map(cell => cell.end + cell.shift));
    } while (end > limit + geometryTolerance);
    for (const { parts } of cells) {
        for (const [index, { point, shift }] of parts.entries()) {
            const offset = point.offset ?? point.lineOffset(point.threshold);
            if (offset === null) return null;
            parts[index] = { paragraph: point.paragraph, offset, shift };
        }
    }
    return { cuts, cells: cells.map(({ parts, shift }) => ({ parts, shift })),
        extra: end - naturalHeight, headerBudget };
}

function planMergedRows(block, available, height, margins, headerBudget, continuationBudget, repeatHeaders) {
    const { split, headerHeight = 0, headerCost = 0 } = block;
    const { rows, boundaries } = split.merged;
    const naturalHeight = block.bottom - split.top;
    const cuts = [];
    let limit = available, extra = 0, next = 0;
    while (naturalHeight + extra > limit + geometryTolerance) {
        if (cuts.length >= continuationBudget) return null;
        const first = next;
        while (next < boundaries.length && rows[boundaries[next]].top + extra <= limit + geometryTolerance) next++;
        if (next === first) return null;
        const index = boundaries[next - 1];
        const repeat = repeatHeaders && headerHeight > 0 && headerCost <= headerBudget;
        if (repeat) headerBudget -= headerCost;
        cuts.push({ index, boundary: rows[index].top, top: limit, height: margins + pageGutter,
            headerHeight: repeat ? headerHeight : 0 });
        extra = limit + margins + pageGutter + (repeat ? headerHeight : 0) - rows[index].top;
        limit += height + pageGutter;
    }
    return { cuts, rows, extra, headerBudget };
}

function paginate(blocks, { height, top, bottom, columns }, unsafe) {
    // Measure the flow as one long column. The browser balances each page
    // between its spanning gaps, so only page boundaries need decorations.
    if (columns > 1) height += (columns - 1) * Math.max(0, height - top - bottom);
    const pages = [];
    const gaps = [];
    const splits = [];
    let start = 0;
    let shift = 0;
    let splitShift = 0;
    let bodyEnd = top;
    let hasContent = false;
    let remainingHeaders = repeatedHeaderBudget;
    let remainingContinuations = rowContinuationBudget;
    const budget = { measurements: rowMeasurementBudget };

    function finishPage() {
        const end = Math.max(start + height, bodyEnd + bottom);
        pages.push({ start, height: end - start });
        return end;
    }

    function advancePage(first, repeat) {
        start = finishPage() + pageGutter;
        const space = start + top - (first.top + shift) + (repeat ? first.headerHeight : 0);
        gaps.push({ block: first, space, repeat, splitShift });
        shift += space;
        if (repeat) remainingHeaders -= first.headerCost;
        bodyEnd = start + top;
        hasContent = false;
    }

    // Keep unplaced blocks on a stack so a table can expand into row groups
    // without repeatedly moving the rest of the document.
    blocks.reverse();
    while (blocks.length) {
        const first = blocks.pop();
        let row = first;
        let groupEnd = -Infinity;
        // A keep-with-next chain stays with the first block after it.
        while (row.keepNext && blocks.length && !blocks.at(-1).forced) {
            groupEnd = Math.max(groupEnd, row.bottom);
            row = blocks.pop();
        }
        if (row.groups && (row !== first || row.bottom + shift + bottom > start + height + geometryTolerance)) {
            // An intact table now crosses a page. Its first row measurement
            // needs natural flow with the old page gaps hidden.
            const groups = row.groups();
            if (!groups) return null;
            for (let index = groups.length - 1; index > 0; index--) blocks.push(groups[index]);
            row = groups[0];
        }
        groupEnd = Math.max(groupEnd, row.bottom);
        const split = remainingContinuations && budget.measurements > 0 && row.measureSplit?.(budget, unsafe);
        if (split) {
            const body = height - top - bottom;
            const available = start + height - bottom - split.top - shift;
            const planSplit = split.merged ? planMergedRows : planRow;
            const source = { ...row, split };
            const trySplit = (space, budget) =>
                planSplit(source, space, height, top + bottom, budget, remainingContinuations, true) ??
                (row.headerHeight > 0 && row.headerCost <= budget
                    ? planSplit(source, space, height, top + bottom, budget, remainingContinuations, false) : null);
            let plan = first.forced ? null : trySplit(available, remainingHeaders);
            let freshPage = false;
            let repeat = false;
            if (!plan && (hasContent || first.forced)) {
                const space = body - (split.top - first.top);
                repeat = first.headerHeight > 0 && first.headerCost <= remainingHeaders;
                if (repeat) plan = trySplit(space - first.headerHeight, remainingHeaders - first.headerCost);
                if (!plan) {
                    repeat = false;
                    plan = trySplit(space, remainingHeaders);
                }
                freshPage = true;
            }
            if (plan) {
                if (freshPage) advancePage(first, repeat);
                for (const _ of plan.cuts) start = finishPage() + pageGutter;
                splits.push({ ...split, plan });
                remainingContinuations -= plan.cuts.length;
                remainingHeaders = plan.headerBudget;
                splitShift += plan.extra;
                shift += plan.extra;
                bodyEnd = groupEnd + shift;
                hasContent = true;
                continue;
            }
        }

        if (first.forced || hasContent && groupEnd + shift + bottom > start + height + geometryTolerance) {
            // Bound the extra DOM and text for documents with many long tables.
            const repeat = first.headerHeight > 0 && first.headerCost <= remainingHeaders &&
                first.headerHeight + groupEnd - first.top + top + bottom <= height + geometryTolerance;
            advancePage(first, repeat);
        }
        // A block or heading group taller than the body gets an extended page.
        bodyEnd = Math.max(bodyEnd, groupEnd + shift);
        hasContent ||= !first.marker;
    }
    finishPage();
    return { pages, gaps, splits };
}

function setPixels(style, property, value) {
    const previous = parseFloat(style.getPropertyValue(property));
    if (Math.abs(previous - value) < geometryTolerance) return;
    style.setProperty(property, value + 'px');
}

function copyHeader(header) {
    const copy = header.cloneNode(true);
    copy.classList.add('word-repeated-header');
    copy.setAttribute('inert', '');
    copy.setAttribute('aria-hidden', 'true');
    copy.querySelector('#word-cell-edit')?.remove();
    copy.querySelector('[data-word-inline-hidden]')?.removeAttribute('data-word-inline-hidden');
    for (const target of copy.querySelectorAll('[data-object-edit]')) {
        for (const attr of ['data-object-edit', 'data-table-paragraph', 'role', 'tabindex',
            'title', 'aria-haspopup', 'aria-label']) target.removeAttribute(attr);
    }
    for (const cell of copy.querySelectorAll('[data-word-cell]')) {
        for (const attr of ['data-word-cell', 'data-table-index', 'data-row', 'data-column', 'tabindex'])
            cell.removeAttribute(attr);
        cell.classList.remove('word-cell-selected');
    }
    for (const hit of copy.querySelectorAll('.find-match')) hit.classList.remove('find-match', 'find-active');
    return copy;
}

function updateTableBreaks(table, requested) {
    const previous = tableBreaks.get(table);
    if (!previous && !requested?.size) return;
    const active = previous ?? new Map();
    for (const [index, entry] of active) {
        if (requested?.get(index)?.repeat === entry.repeat) continue;
        for (const row of entry.rows) row.remove();
        active.delete(index);
    }
    for (const [index, gap] of requested ?? []) {
        let entry = active.get(index);
        if (!entry) {
            const spacer = table.ownerDocument.createElement('tr');
            spacer.className = 'word-table-gap';
            spacer.setAttribute('aria-hidden', 'true');
            spacer.insertCell();
            const rows = [spacer];
            if (gap.repeat) rows.push(...sourceRows(table.tHead).map(copyHeader));
            gap.block.row.before(...rows);
            entry = { rows, repeat: gap.repeat };
            active.set(index, entry);
        }
        gap.element = entry.rows[0];
    }
    if (active.size) tableBreaks.set(table, active);
    else tableBreaks.delete(table);
}

function textPosition(nodes, offset, preferNext = false) {
    for (const node of nodes) {
        if (offset < node.length || offset === node.length && !preferNext) return [node, offset];
        offset -= node.length;
    }
    const last = nodes.at(-1);
    return last && [last, last.length];
}

function preserveTableSelection(table, rows, update) {
    const selection = table.ownerDocument.getSelection();
    function endpoint(node, offset) {
        const element = node?.nodeType === Node.ELEMENT_NODE ? node : node?.parentElement;
        const paragraph = element?.closest('p, h1, h2, h3, blockquote');
        if (!rows.has(paragraph?.parentElement.parentElement)) return { node, offset };
        const range = table.ownerDocument.createRange();
        range.selectNodeContents(paragraph);
        range.setEnd(node, offset);
        return { paragraph, offset: range.toString().length, preferNext: offset === 0 };
    }
    const anchor = endpoint(selection?.anchorNode, selection?.anchorOffset);
    const focus = endpoint(selection?.focusNode, selection?.focusOffset);
    update();
    if (!anchor.paragraph && !focus.paragraph) return;
    const resolve = point => point.paragraph
        ? textPosition(textNodes(point.paragraph), point.offset, point.preferNext) ?? [point.paragraph, 0]
        : [point.node, point.offset];
    const start = resolve(anchor);
    const end = resolve(focus);
    if (start && end) selection.setBaseAndExtent(...start, ...end);
}

function shiftParagraph(paragraph, breaks, shift, restore) {
    if (!breaks.length) {
        if (shift) {
            setPixels(paragraph.style, '--word-row-offset', shift);
            paragraph.classList.add('word-shifted-text');
            restore.push(() => {
                paragraph.style.removeProperty('--word-row-offset');
                paragraph.classList.remove('word-shifted-text');
            });
        }
        return shift;
    }
    // Keep the paragraph as one edit target. Each text segment keeps its own
    // formatting and find marks, and retains its natural inline layout.
    const doc = paragraph.ownerDocument;
    const nodes = textNodes(paragraph);
    const range = doc.createRange();
    const segments = [];
    for (const part of [...breaks, { offset: paragraph.textContent.length, shift }]) {
        const span = doc.createElement('span');
        span.className = 'word-shifted-text';
        setPixels(span.style, '--word-row-offset', shift);
        const start = segments.length ? breaks[segments.length - 1].offset : 0;
        range.setStart(...textPosition(nodes, start, true));
        range.setEnd(...textPosition(nodes, part.offset));
        let content = range.cloneContents();
        let ancestor = range.commonAncestorContainer;
        if (ancestor.nodeType === Node.TEXT_NODE) ancestor = ancestor.parentElement;
        while (ancestor !== paragraph) {
            const wrapper = ancestor.cloneNode(false);
            wrapper.append(content);
            content = wrapper;
            ancestor = ancestor.parentElement;
        }
        span.append(content);
        segments.push(span);
        if (segments.length <= breaks.length) shift = part.shift;
    }
    const original = Array.from(paragraph.childNodes);
    paragraph.replaceChildren(...segments);
    restore.push(() => paragraph.replaceChildren(...original));
    return shift;
}

function applyRowSplit(row, plan, restore) {
    const doc = row.ownerDocument;
    row.classList.add('word-split-row');
    restore.push(() => row.classList.remove('word-split-row'));
    for (const [index, cell] of Array.from(row.cells).entries()) {
        const { parts, shift } = plan.cells[index];
        if (!parts.length) continue;
        let next = 0, offset = 0;
        for (const [index, paragraph] of Array.from(cell.children).entries()) {
            if (parts[next]?.paragraph === index && parts[next].offset === 0) offset = parts[next++].shift;
            const start = next;
            while (parts[next]?.paragraph === index) next++;
            offset = shiftParagraph(paragraph, parts.slice(start, next), offset, restore);
        }
        const extension = doc.createElement('span');
        extension.className = 'word-row-extension';
        extension.setAttribute('aria-hidden', 'true');
        setPixels(extension.style, 'height', shift);
        cell.append(extension);
        restore.push(() => extension.remove());
    }
}

function applyMergedSplit(source, plan, restore) {
    let shift = 0, next = 0;
    return plan.rows.map(({ top, height, cells }, index) => {
        const row = source[index];
        const target = top + shift;
        const firstCut = next;
        const cut = plan.cuts[next];
        if (cut?.index === index + 1) {
            shift = cut.top + cut.height + cut.headerHeight - cut.boundary;
            height = cut.boundary + shift - target;
            next++;
        }
        row.classList.add('word-merged-row');
        setPixels(row.style, '--word-merged-row-height', height);
        const anchors = cells.map(({ column, anchor, before, width, end }) => {
            const cell = row.cells[column];
            let offset = target - top;
            for (let point = firstCut; point < plan.cuts.length; point++) {
                const cut = plan.cuts[point];
                if (cut.index > end || cut.boundary > before + geometryTolerance) break;
                offset = cut.top + cut.height + cut.headerHeight - cut.boundary;
            }
            return { cell, top: anchor + offset, width };
        });
        restore.push(() => {
            row.classList.remove('word-merged-row');
            row.style.removeProperty('--word-merged-row-height');
            for (const { cell } of anchors) cell.style.removeProperty('--word-merged-cell-offset');
        });
        return { row, top: target, height, anchors };
    });
}

function applyTableSplit(table, row, plan, source) {
    const doc = table.ownerDocument;
    const restore = [];
    const overlays = [];
    const merge = plan.rows ? applyMergedSplit(source, plan, restore) : null;
    if (!merge) applyRowSplit(row, plan, restore);
    for (const cut of plan.cuts) {
        const overlay = doc.createElement('div');
        overlay.className = 'word-table-continuation';
        overlay.setAttribute('aria-hidden', 'true');
        overlay.setAttribute('inert', '');
        setPixels(overlay.style, 'height', cut.height);
        if (cut.headerHeight) {
            const repeated = doc.createElement('table');
            repeated.createTHead().append(...sourceRows(table.tHead).map(copyHeader));
            setPixels(repeated.style, 'height', cut.headerHeight);
            overlay.append(repeated);
        }
        table.parentElement.append(overlay);
        overlays.push(overlay);
    }
    return { row, plan, overlays, restore, merge };
}

function updateTableSplits(table, requested) {
    const active = tableSplits.get(table) ?? new Map();
    const changed = new Set();
    for (const [index, entry] of active) {
        const next = requested?.get(index);
        if (!next || JSON.stringify(next.plan) !== JSON.stringify(entry.plan)) changed.add(index);
    }
    for (const index of requested?.keys() ?? []) {
        if (!active.has(index)) changed.add(index);
    }
    if (!changed.size) return;
    const rows = new Set();
    for (const index of changed) {
        const previous = active.get(index);
        const next = requested?.get(index);
        if (previous && !previous.merge) rows.add(previous.row);
        if (next && !next.plan.rows) rows.add(next.row);
    }
    const source = sourceRows(table);
    preserveTableSelection(table, rows, () => {
        for (const index of changed) {
            const previous = active.get(index);
            if (previous) {
                for (const restore of previous.restore) restore();
                for (const overlay of previous.overlays) overlay.remove();
                active.delete(index);
            }
            const next = requested?.get(index);
            if (next) active.set(index, applyTableSplit(table, next.row, next.plan,
                next.plan.rows && source.slice(index, index + next.plan.rows.length)));
        }
    });
    if (active.size) tableSplits.set(table, active);
    else tableSplits.delete(table);
}

function mergedOffsets(entry, origin, zoom) {
    const offsets = [];
    for (const { row, top, height, anchors } of entry.merge) {
        const rect = row === entry.row ? origin : row.getBoundingClientRect();
        if (Math.abs((rect.top - origin.top) / zoom - top) > geometryTolerance ||
            Math.abs(rect.height / zoom - height) > geometryTolerance) return null;
        for (const { cell, top, width } of anchors) {
            if (Math.abs(cell.getBoundingClientRect().width / zoom - width) > geometryTolerance) return null;
            // Growing a row can move middle- or bottom-aligned content within its cell.
            const previous = parseFloat(cell.style.getPropertyValue('--word-merged-cell-offset')) || 0;
            const actual = (cell.firstElementChild.getBoundingClientRect().top - origin.top) / zoom - previous;
            offsets.push([cell, top - actual]);
        }
    }
    return offsets;
}

function positionTableSplits(tables, zoom) {
    const unsafe = new Set();
    const positions = [];
    for (const table of tables) {
        const wrap = table.parentElement;
        const wrapRect = wrap.getBoundingClientRect();
        const tableRect = table.getBoundingClientRect();
        const width = tableRect.width / zoom;
        const left = (tableRect.left - wrapRect.left) / zoom + wrap.scrollLeft;
        let columns;
        for (const entry of tableSplits.get(table).values()) {
            const origin = entry.row.getBoundingClientRect();
            const offsets = entry.merge ? mergedOffsets(entry, origin, zoom) : [];
            if (!offsets) {
                unsafe.add(entry.row);
                continue;
            }
            const top = (origin.top - wrapRect.top) / zoom;
            if (!columns && entry.overlays.some(overlay => overlay.firstElementChild)) {
                columns = Array.from(table.querySelectorAll(':scope > colgroup > col'),
                    column => column.getBoundingClientRect().width / zoom);
            }
            positions.push({ entry, offsets, top, left, width, columns });
        }
    }
    // A failed merge triggers another pagination pass. Only write positions
    // after all tables have been measured and their merged rows validated.
    if (unsafe.size) return unsafe;
    for (const { entry, offsets, top, left, width, columns } of positions) {
        for (const [cell, offset] of offsets) setPixels(cell.style, '--word-merged-cell-offset', offset);
        for (const [index, overlay] of entry.overlays.entries()) {
            setPixels(overlay.style, 'top', top + entry.plan.cuts[index].top);
            setPixels(overlay.style, 'left', left);
            setPixels(overlay.style, 'width', width);
            const header = overlay.firstElementChild;
            if (!header || !columns.length || columns.some(width => width <= 0)) continue;
            const doc = header.ownerDocument;
            const group = header.querySelector('colgroup') ?? header.insertBefore(doc.createElement('colgroup'), header.firstChild);
            if (!group.childElementCount) for (const _ of columns) group.append(doc.createElement('col'));
            for (const [index, column] of Array.from(group.children).entries()) setPixels(column.style, 'width', columns[index]);
        }
    }
    return unsafe;
}

// Find updates replace the contents of the protected node before scrolling to
// a match. Keep its page breaks in place while the new highlights are rendered.
export function retainTableBreaks(oldTable, newTable) {
    const previous = tableBreaks.get(oldTable);
    const splits = tableSplits.get(oldTable);
    if ((!previous && !splits) || !newTable) return;
    const rows = sourceRows(newTable);
    const requested = new Map();
    for (const [index, { repeat }] of previous ?? []) {
        requested.set(index, { block: { row: rows[index] }, repeat });
    }
    updateTableBreaks(newTable, requested);
    for (const [index, { element }] of requested) element.style.height = previous.get(index).rows[0].style.height;
    if (!splits) return;
    updateTableSplits(newTable, new Map([...splits].map(([index, { plan }]) => [index, { row: rows[index], plan }])));
    for (const [index, { overlays, merge }] of tableSplits.get(newTable)) {
        if (merge) {
            for (const [row, { anchors }] of merge.entries()) {
                const oldAnchors = splits.get(index).merge[row].anchors;
                for (const [column, { cell }] of anchors.entries()) {
                    cell.style.setProperty('--word-merged-cell-offset',
                        oldAnchors[column].cell.style.getPropertyValue('--word-merged-cell-offset'));
                }
            }
        }
        for (const [cut, overlay] of overlays.entries()) {
            const old = splits.get(index).overlays[cut];
            overlay.style.cssText = old.style.cssText;
            const columns = old.querySelector('colgroup');
            if (columns) overlay.firstElementChild.prepend(columns.cloneNode(true));
        }
    }
}

function positionColumnGaps(editor, pages, gaps, zoom, { height, top, bottom }) {
    const bounds = editor.dom.getBoundingClientRect();
    const sizes = [];
    let start = 0, contentTop = top;
    // Read every balanced segment before resizing any spanner. An indivisible
    // block can extend the page, just as in the single-column layout.
    for (const [index, page] of pages.entries()) {
        const gap = gaps[index] && editor.nodeDOM(gaps[index].block.pos).previousElementSibling;
        const rect = gap?.getBoundingClientRect();
        const end = rect ? (rect.top - bounds.top) / zoom : bounds.height / zoom - bottom;
        const content = end - contentTop;
        page.start = start;
        page.height = Math.max(height, top + content + bottom);
        if (gap) {
            sizes.push([gap, page.height - content + pageGutter]);
            contentTop = (rect.bottom - bounds.top) / zoom;
            start += page.height + pageGutter;
        }
    }
    for (const [gap, size] of sizes) setPixels(gap.style, 'height', size);
}

function positionGaps(editor, gaps, zoom, previous) {
    if (!gaps.length) return;
    // A wrap on the last page often leaves every earlier break untouched. The
    // cached blocks survive offset remapping, but a replaced widget needs sizing.
    if (previous?.length === gaps.length && gaps.every(({ block, space, splitShift }, index) =>
        previous[index].block === block && previous[index].space === space &&
        previous[index].splitShift === splitShift &&
        previous[index].element === editor.nodeDOM(block.pos).previousElementSibling)) return previous;
    const origin = editor.dom.getBoundingClientRect().top;
    const sizes = [];
    let existingShift = 0;
    for (const entry of gaps) {
        const { block, space, splitShift } = entry;
        const target = block.row ?? editor.nodeDOM(block.pos);
        const gap = entry.element ??= target.previousElementSibling;
        const shiftedTop = (target.getBoundingClientRect().top - origin) / zoom;
        const contribution = shiftedTop - block.top - existingShift - splitShift;
        existingShift += contribution;
        const currentSize = gap.getBoundingClientRect().height / zoom + (parseFloat(gap.style.marginBottom) || 0);
        sizes.push([gap, currentSize + space - contribution]);
    }
    // Measure all existing gaps before changing any. Their contribution
    // includes collapsed paragraph margins and any repeated table headers.
    for (const [gap, size] of sizes) {
        setPixels(gap.style, 'height', Math.max(1, size));
        if (gap.tagName !== 'TR') setPixels(gap.style, 'margin-bottom', Math.min(0, size - 1));
    }
    return gaps;
}

// Page furniture stays outside the editable DOM. Gap widgets only change the
// view, so adding or moving a break creates no paragraph or undo step.
export function pagePlugin(currentPage) {
    const plugin = new Plugin({
        state: {
            init: (_, state) => pageDecorations(state.doc),
            apply(tr, previous) {
                const automatic = tr.getMeta(plugin);
                if (automatic) return pageDecorations(tr.doc, automatic);
                if (!tr.docChanged) return previous;
                const mapped = new Set([...previous.automatic].map(pos => tr.mapping.map(pos, 1)));
                const pos = editedTextblock(tr);
                if (pos === undefined) return pageDecorations(tr.doc, mapped);
                const root = tr.getMeta('appendedTransaction');
                const before = root && previous.edit?.before === root.before && previous.edit.pos === pos
                    ? root.before : tr.before;
                return {
                    automatic: mapped,
                    positions: previous.positions.map(pos => tr.mapping.map(pos, -1)),
                    decorations: previous.decorations.map(tr.mapping, tr.doc),
                    edit: { before, pos },
                };
            },
        },
        props: { decorations(state) { return this.getState(state).decorations; } },
        view(editor) {
            const paper = editor.dom.parentElement;
            const layer = document.createElement('div');
            layer.className = 'word-pages';
            paper.append(layer);
            paper.classList.add('word-paginated');

            let frame;
            let previousPage;
            let stories;
            let edited = false;
            let editedPos;
            let needsLayout = true;
            let editorBounds;
            let previousZoom;
            let cachedFlow;
            let hasTableFurniture = false;
            const frames = [];
            const currentZoom = () => editor.dom.currentCSSZoom ?? (parseFloat(getComputedStyle(paper).zoom) || 1);
            function measureEdit(bounds, zoom, natural) {
                const index = editor.state.doc.resolve(editedPos).index();
                const block = cachedFlow.blocks[index];
                const dom = editor.nodeDOM(editedPos);
                if (bounds.width !== cachedFlow.width || dom !== block?.dom || block.marker) return;
                const rect = dom.getBoundingClientRect();
                const delta = rect.height - block.height;
                const previous = natural ? cachedFlow : editorBounds;
                if (rect.width !== block.width || delta !== bounds.height - previous.height ||
                    !rect.height || !block.height) return;
                if (natural && Math.abs((rect.top - bounds.top) / zoom - block.top) > geometryTolerance) return;
                return { block, rect, delta };
            }
            function updateFlow({ block, rect, delta }, zoom) {
                block.height = rect.height;
                cachedFlow.height += delta;
                shiftBlocks(cachedFlow.blocks, editor.state.doc, editedPos, delta / zoom);
            }
            function applyPagination({ pages, gaps, splits }, tables, zoom, geometry) {
                const blockGaps = new Map();
                const requested = new Map();
                const splitRows = new Map();
                for (const split of splits) {
                    if (!splitRows.has(split.table)) splitRows.set(split.table, new Map());
                    splitRows.get(split.table).set(split.index, split);
                }
                for (const gap of gaps) {
                    const { table, index, pos } = gap.block;
                    if (table) {
                        if (!requested.has(table)) requested.set(table, new Map());
                        requested.get(table).set(index, gap);
                    } else blockGaps.set(pos, gap);
                }
                const { positions } = plugin.getState(editor.state);
                if (positions.length !== blockGaps.size || positions.some(pos => !blockGaps.has(pos))) {
                    const automatic = new Set();
                    for (const [pos, gap] of blockGaps) {
                        if (!gap.block.forced) automatic.add(pos);
                    }
                    editor.dispatch(editor.state.tr.setMeta(plugin, automatic).setMeta('addToHistory', false));
                }
                for (const table of tables) {
                    updateTableBreaks(table, requested.get(table));
                    updateTableSplits(table, splitRows.get(table));
                }
                hasTableFurniture = requested.size > 0 || splitRows.size > 0;
                if (geometry.columns > 1) {
                    positionColumnGaps(editor, pages, gaps, zoom, geometry);
                    return new Set();
                }
                const positioned = positionGaps(editor, gaps, zoom, cachedFlow?.gaps);
                if (cachedFlow) cachedFlow.gaps = positioned;
                return positionTableSplits(splitRows.keys(), zoom);
            }
            function draw() {
                frame = null;
                if (editor.composing || print.matches) return;
                const page = currentPage();
                const columns = columnCount(page);
                const pageChanged = page !== previousPage;
                const zoom = currentZoom();
                const canReuse = !needsLayout && !pageChanged && edited && cachedFlow && zoom === previousZoom &&
                    cachedFlow.tables.every(table => table.parentElement?.firstElementChild === table &&
                        table.parentElement.parentElement === editor.dom);
                // In one column a paragraph can be checked at its visible
                // width. After a wrap, use natural flow if table furniture is
                // present. Balanced columns always need the natural bounds.
                const natural = columns > 1 || hasTableFurniture;
                const visible = canReuse && columns === 1 && measureEdit(editor.dom.getBoundingClientRect(), zoom, false);
                if (visible?.delta === 0) {
                    edited = false;
                    return;
                }
                const visibleEdit = !natural && visible;
                const { selection } = editor.state;
                const keepCaret = edited && editor.editable && editor.hasFocus() && selection.empty;
                edited = false;
                needsLayout = false;
                const caret = keepCaret ? editor.coordsAtPos(selection.head) : null;
                previousPage = page;
                let pages, width;
                let unsafe = new Set();
                for (let attempt = 0; attempt < 3; attempt++) {
                    const geometry = pageGeometry(editor.dom, page);
                    previousZoom = zoom;
                    let measured = cachedFlow;
                    let layout;
                    if (visibleEdit && attempt === 0) {
                        updateFlow(visibleEdit, zoom);
                        layout = paginateFlow(measured, geometry, undefined, zoom, unsafe);
                    }
                    if (!layout) {
                        const { positions } = plugin.getState(editor.state);
                        const measuring = columns > 1 || positions.length || hasTableFurniture;
                        if (measuring) paper.classList.add('word-measuring');
                        try {
                            const bounds = editor.dom.getBoundingClientRect();
                            const edit = canReuse && attempt === 0 && (natural || visibleEdit) &&
                                measureEdit(bounds, zoom, true);
                            if (edit) updateFlow(edit, zoom);
                            else {
                                const eachBlock = callback => editor.state.doc.forEach((node, pos) =>
                                    callback(node, pos, editor.nodeDOM(pos)));
                                measured = measureBlocks(eachBlock, zoom, bounds);
                            }
                            layout = paginateFlow(measured, geometry, bounds.top, zoom, unsafe);
                            cachedFlow = measured;
                        } finally {
                            if (measuring) paper.classList.remove('word-measuring');
                        }
                    }
                    pages = layout.pages;
                    width = measured.width;
                    const failed = applyPagination(layout, measured.tables, zoom, geometry);
                    if (!failed.size) break;
                    // Some browsers redistribute merged row heights. Retry without
                    // failed merges, then without any merges. Recompute line cuts
                    // against the current text nodes after changing split widgets.
                    unsafe = attempt === 0 ? failed : null;
                }

                if (pageChanged) {
                    const nextStories = JSON.stringify([page?.header, page?.footer, page?.differentFirstPage,
                        page?.firstHeader, page?.firstFooter]);
                    if (stories !== nextStories) {
                        stories = nextStories;
                        frames.length = 0;
                        layer.replaceChildren();
                    }
                }
                while (frames.length > pages.length) frames.pop().dom.remove();
                for (const [index, geometry] of pages.entries()) {
                    if (!frames[index]) {
                        frames[index] = pageFrame(page, index + 1);
                        layer.append(frames[index].dom);
                    }
                    const { dom, fields } = frames[index];
                    setPixels(dom.style, 'top', geometry.start);
                    setPixels(dom.style, 'height', geometry.height);
                    for (const [span, template] of fields) {
                        const text = template.replaceAll('\f', String(index + 1)).replaceAll('\v', String(pages.length));
                        if (span.textContent !== text) span.textContent = text;
                    }
                }
                const last = pages.at(-1);
                setPixels(paper.style, '--paper-height', last.start + last.height);
                // Ignore changes to height from gaps, but remeasure if a scrollbar changed the width.
                editorBounds = editor.dom.getBoundingClientRect();
                if (editorBounds.width !== width) invalidate();
                if (caret && Math.abs(editor.coordsAtPos(selection.head).top - caret.top) >= 1) {
                    editor.dispatch(editor.state.tr.scrollIntoView());
                }
                paper.dispatchEvent(new Event('word-pagination'));
            }

            function schedule() {
                if (frame == null && window.requestAnimationFrame) frame = requestAnimationFrame(draw);
            }
            function invalidate() {
                needsLayout = true;
                schedule();
            }
            const observer = new ResizeObserver(() => {
                // A pending draw already checks the editor width and height.
                if (frame != null) return;
                const { width, height } = editor.dom.getBoundingClientRect();
                if (width !== editorBounds?.width || height !== editorBounds?.height) invalidate();
            });
            observer.observe(editor.dom);
            const root = document.documentElement;
            const rootGeometry = () => rootGeometryProperties.map(property => root.style.getPropertyValue(property)).join(';');
            let geometry = rootGeometry();
            let mode = document.body.dataset.mode;
            const layoutObserver = new MutationObserver(() => {
                const nextGeometry = rootGeometry();
                const nextMode = document.body.dataset.mode;
                if (nextGeometry === geometry && nextMode === mode) return;
                geometry = nextGeometry;
                mode = nextMode;
                invalidate();
            });
            layoutObserver.observe(root, { attributes: true, attributeFilter: ['style'] });
            layoutObserver.observe(document.body, { attributes: true, attributeFilter: ['data-mode'] });
            const print = window.matchMedia('print');
            print.addEventListener?.('change', invalidate);
            function contentLoaded(event) {
                if (!event.target.closest?.('.word-repeated-header')) invalidate();
            }
            window.addEventListener('resize', invalidate);
            editor.dom.addEventListener('load', contentLoaded, true);
            editor.dom.addEventListener('error', contentLoaded, true);
            editor.dom.addEventListener('compositionend', invalidate);
            document.fonts?.addEventListener('loadingdone', invalidate);
            if (window.requestAnimationFrame) schedule();
            else draw();
            return {
                update(view, previous) {
                    if (view.state.doc !== previous.doc) {
                        const edit = plugin.getState(view.state).edit;
                        const mode = document.body.dataset.mode;
                        if (edit?.before !== previous.doc || edited && editedPos !== edit.pos ||
                            mode === 'suggesting' || mode === 'viewing') needsLayout = true;
                        editedPos = edit?.pos;
                        edited = true;
                    }
                    if (edited || currentPage() !== previousPage) schedule();
                },
                destroy() {
                    if (frame != null) cancelAnimationFrame(frame);
                    observer.disconnect?.();
                    layoutObserver.disconnect();
                    print.removeEventListener?.('change', invalidate);
                    window.removeEventListener('resize', invalidate);
                    editor.dom.removeEventListener('load', contentLoaded, true);
                    editor.dom.removeEventListener('error', contentLoaded, true);
                    editor.dom.removeEventListener('compositionend', invalidate);
                    document.fonts?.removeEventListener('loadingdone', invalidate);
                    for (const table of editor.dom.querySelectorAll('.word-table')) {
                        updateTableBreaks(table);
                        updateTableSplits(table);
                    }
                    paper.classList.remove('word-paginated');
                    paper.style.removeProperty('--paper-height');
                    layer.remove();
                    paper.dispatchEvent(new Event('word-pagination'));
                },
            };
        },
    });
    return plugin;
}

function pageFrame(page, number) {
    const dom = document.createElement('div');
    dom.className = 'word-page-frame';
    const fields = [];
    const first = number === 1 && page?.differentFirstPage;
    for (const kind of ['header', 'footer']) {
        const story = document.createElement('div');
        story.className = 'word-' + kind;
        const lines = first ? (kind === 'header' ? page.firstHeader : page.firstFooter) : page?.[kind];
        for (const line of lines ?? []) {
            const paragraph = document.createElement('p');
            paragraph.style.cssText = paragraphStyle(line.paragraph);
            paragraph.style.textAlign = line.align;
            const parts = line.text.split('\t');
            if (parts.length > 1) paragraph.className = 'word-tabs';
            for (const part of parts) {
                const span = document.createElement('span');
                const text = part.replaceAll('\f', String(number));
                span.textContent = text;
                if (part.includes('\v')) fields.push([span, part]);
                paragraph.append(span);
            }
            story.append(paragraph);
        }
        dom.append(story);
    }
    return { dom, fields };
}
