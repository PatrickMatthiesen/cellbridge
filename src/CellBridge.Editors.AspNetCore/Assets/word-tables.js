import { paragraphStyle, pictureDOM } from './word-layout.js';

const headingTags = new Map([
    ['heading1', 'h1'], ['heading2', 'h2'], ['heading3', 'h3'], ['quote', 'blockquote'],
]);
const marks = [['bold', 'strong'], ['italic', 'em'], ['underline', 'u'], ['strike', 's']];
const alignments = new Set(['left', 'center', 'right', 'justify']);
const verticalAlignments = new Set(['top', 'middle', 'bottom']);
const objectMenuShortcuts = 'Shift+F10 ContextMenu';
const borderStyles = new Set(['solid', 'double', 'dotted', 'dashed']);
const sides = ['top', 'right', 'bottom', 'left'];
const fontProperties = ['fontFamily', 'fontSize', 'fontStyle', 'fontWeight', 'fontStretch', 'fontVariant',
    'fontKerning', 'fontFeatureSettings', 'fontVariationSettings', 'letterSpacing', 'wordSpacing'];
const lineProperties = ['lineHeight', 'textIndent', 'textAlign', 'textTransform', 'direction',
    'unicodeBidi', 'tabSize', 'whiteSpace', 'overflowWrap', 'wordBreak'];
const highlightColors = new Map([
    ['black', '#000000'], ['blue', '#0000ff'], ['cyan', '#00ffff'], ['green', '#00ff00'],
    ['magenta', '#ff00ff'], ['red', '#ff0000'], ['yellow', '#ffff00'], ['white', '#ffffff'],
    ['darkBlue', '#000080'], ['darkCyan', '#008080'], ['darkGreen', '#008000'], ['darkMagenta', '#800080'],
    ['darkRed', '#800000'], ['darkYellow', '#808000'], ['darkGray', '#808080'], ['lightGray', '#c0c0c0'],
]);

const rgb = value => typeof value === 'string' && /^#[0-9a-f]{6}$/i.test(value) ? value : null;
const between = (value, min, max) => Number.isFinite(value) && value >= min && value <= max;
const twips = value => between(value, 0, 31_680) ? `${value / 20}pt` : null;
const css = styles => styles.filter(Boolean).join(';') || null;

function widthStyle(width, fitContainer = false) {
    if (width?.unit === 'twips' && width.value > 0) {
        const points = twips(width.value);
        if (points) return fitContainer ? `width:min(100%, ${points})` : `width:${points}`;
    }
    if (width?.unit === 'percent' && between(width.value, 0, 100)) return `width:${width.value}%`;
    return null;
}

function borderStyle(border) {
    if (border?.style === 'none') return 'none';
    if (!borderStyles.has(border?.style) || !between(border.points, 0, 12)) return null;
    return `${border.points}pt ${border.style} ${rgb(border.color) ?? 'currentColor'}`;
}

function spanAttribute(value, limit) {
    return Number.isInteger(value) && value > 1 && value <= limit ? value : null;
}

function cellAttributes(cell, header) {
    const styles = [widthStyle(cell.width)];
    const fill = rgb(cell.fill);
    if (fill) styles.push(`background-color:${fill}`);
    if (verticalAlignments.has(cell.verticalAlign)) styles.push(`vertical-align:${cell.verticalAlign}`);
    for (const side of sides) {
        const padding = twips(cell.padding?.[side]);
        const border = borderStyle(cell.borders?.[side]);
        if (padding) styles.push(`padding-${side}:${padding}`);
        if (border) styles.push(`border-${side}:${border}`);
    }
    return {
        colspan: spanAttribute(cell.colSpan, 128),
        rowspan: spanAttribute(cell.rowSpan, 512),
        scope: header ? 'col' : null,
        style: css(styles),
    };
}

function runStyles(run) {
    const styles = [];
    if (typeof run.font === 'string' && run.font.length <= 255 && run.font.trim()) {
        // CSS string escapes keep quotes and control characters inside the font name.
        const font = run.font.replace(/["\\\x00-\x1f\x7f]/g, character => `\\${character.codePointAt(0).toString(16)} `);
        styles.push(`font-family:"${font}"`);
    }
    if (between(run.size, 0.5, 1638)) styles.push(`font-size:${run.size}pt`);
    const color = rgb(run.color);
    if (color) styles.push(`color:${color}`);
    const highlight = highlightColors.get(run.highlight);
    if (highlight) styles.push(`background-color:${highlight}`);
    return css(styles);
}

function objectEditAttributes(kind, tableParagraph, description) {
    const title = kind === 'text' ? 'Edit table text' : 'Picture properties';
    const preview = description.trim().slice(0, 80);
    return {
        'data-object-edit': kind, 'data-table-paragraph': tableParagraph ?? null,
        role: 'button', tabindex: '0', title, 'aria-haspopup': kind === 'picture' ? 'dialog' : null,
        'aria-keyshortcuts': objectMenuShortcuts,
        'aria-label': preview ? `${title} for ${preview}` : title,
    };
}

export function editablePictureDOM(picture, editable, tableParagraph) {
    const [tag, attrs] = pictureDOM(picture);
    return [tag, {
        ...attrs,
        ...(editable && picture.canEdit === true
            ? objectEditAttributes('picture', tableParagraph, picture.alt ?? '') : {}),
    }];
}

export function* tableLayouts(table) {
    if (!table) return;
    yield table;
    for (const row of table.rows)
        for (const cell of row.cells)
            for (const nested of cell.nestedTables ?? [])
                yield* tableLayouts(nested.table);
}

export function styleCellEditor(input, paragraph) {
    const { ownerDocument } = paragraph;
    const window = ownerDocument.defaultView;
    const style = window.getComputedStyle(paragraph);
    const { NodeFilter } = window;
    const text = ownerDocument.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT).nextNode();
    const run = text ? window.getComputedStyle(text.parentElement) : style;
    // The textarea has one font. Use the first run for font and the paragraph for line layout.
    for (const property of [...fontProperties, 'color']) input.style[property] = run[property] || style[property];
    for (const property of [...lineProperties, 'backgroundColor']) input.style[property] = style[property];
    for (const side of ['Top', 'Right', 'Bottom', 'Left']) {
        input.form.style[`margin${side}`] = style[`margin${side}`];
        input.style[`padding${side}`] = style[`padding${side}`];
        for (const property of ['Width', 'Style', 'Color']) {
            const name = `border${side}${property}`;
            input.style[name] = style[name];
        }
    }
}

export function atTextareaLineBoundary(input, backward) {
    const offset = input.selectionStart;
    if (offset !== input.selectionEnd) return false;
    const { value, ownerDocument } = input;
    const edge = backward ? 0 : value.length;
    if (offset === edge) return true;
    const between = backward ? value.slice(0, offset) : value.slice(offset);
    if (between.includes('\n')) return false;

    // Textarea contents do not expose DOM ranges. Measure soft wraps with the
    // rendered width (excluding any scrollbar) and the same text styles.
    const style = ownerDocument.defaultView.getComputedStyle(input);
    const width = input.clientWidth - (parseFloat(style.paddingLeft) || 0) - (parseFloat(style.paddingRight) || 0);
    if (!(width > 0) || input.wrap === 'off') return true;
    const mirror = ownerDocument.createElement('div');
    Object.assign(mirror.style, {
        position: 'fixed', visibility: 'hidden', pointerEvents: 'none', inset: '0 auto auto 0',
        boxSizing: 'content-box', width: `${width}px`, margin: '0', padding: '0', border: '0',
    });
    for (const property of [...fontProperties, ...lineProperties]) {
        mirror.style[property] = style[property];
    }
    // A terminal newline needs a measurable final line.
    const text = ownerDocument.createTextNode(value.endsWith('\n') ? `${value}\u200b` : value);
    mirror.append(text);
    input.parentElement.append(mirror);
    try {
        const range = ownerDocument.createRange();
        const topAt = offset => {
            range.setStart(text, offset);
            range.collapse(true);
            // A soft wrap can return both the previous line's end and this line's start.
            const rects = range.getClientRects();
            return rects[rects.length - 1]?.top;
        };
        const caret = topAt(offset);
        const boundary = topAt(edge);
        return caret != null && boundary != null && Math.abs(caret - boundary) < 1;
    } finally {
        mirror.remove();
    }
}

export function tableDOM(table, matches = [], editable = false) {
    // Search provides ordered, non-overlapping ranges on the table's flattened text.
    // Paragraph offsets include its tabs and newlines, even where HTML cells omit them.
    let matchIndex = 0;
    function runDOM(run, offset) {
        const children = [];
        const end = offset + run.text.length;
        let start = offset;
        while (matchIndex < matches.length && start < end) {
            const match = matches[matchIndex];
            if (match.end <= start) {
                matchIndex++;
                continue;
            }
            if (match.offset >= end) break;
            const hitStart = Math.max(start, match.offset);
            const hitEnd = Math.min(end, match.end);
            if (hitStart > start) children.push(run.text.slice(start - offset, hitStart - offset));
            children.push(['span', { class: match.className }, run.text.slice(hitStart - offset, hitEnd - offset)]);
            start = hitEnd;
        }
        if (start < end) children.push(run.text.slice(start - offset));

        const style = runStyles(run);
        if (!style && !marks.some(([mark]) => run[mark] === true)) return children;
        let content = style ? [['span', { style }, ...children]] : children;
        for (const [mark, tag] of marks)
            if (run[mark] === true) content = [[tag, ...content]];
        return content;
    }

    function paragraphDOM(paragraph) {
        const children = [];
        let offset = paragraph.offset;
        for (const run of paragraph.runs) {
            children.push(...runDOM(run, offset));
            offset += run.text.length;
        }
        const { tableParagraph } = paragraph;
        const canTarget = editable && Number.isSafeInteger(tableParagraph) && tableParagraph >= 0;
        if (paragraph.picture) children.push(editablePictureDOM(paragraph.picture, canTarget, tableParagraph));
        const align = alignments.has(paragraph.align) ? paragraph.align : null;
        const height = between(paragraph.lineSpacing, 1 / 240, 100)
            ? paragraph.lineSpacing : twips(paragraph.lineTwips);
        return [headingTags.get(paragraph.style) ?? 'p', {
            style: css([paragraph.layout && paragraphStyle(paragraph.layout),
                align && `text-align:${align}`, height && `line-height:${height}`, 'white-space:pre-wrap']),
            ...(canTarget && !paragraph.picture && paragraph.canEditText === true
                ? objectEditAttributes('text', tableParagraph, paragraph.runs.map(run => run.text).join('')) : {}),
        }, ...children];
    }

    function cellContent(cell) {
        const content = [];
        let next = 0;
        const tables = cell.nestedTables ?? [];
        for (let index = 0; index <= cell.paragraphs.length; index++) {
            while (tables[next]?.beforeParagraph === index) content.push(renderTable(tables[next++].table));
            if (index < cell.paragraphs.length) content.push(paragraphDOM(cell.paragraphs[index]));
        }
        return content;
    }

    function renderTable(layout) {
        // A fixed nested width can enlarge an auto-sized parent before max-width
        // takes effect. Constrain it while the browser sizes the parent columns.
        const styles = [widthStyle(layout.width, layout !== table && layout.fixedLayout)];
        if (layout.fixedLayout === true) styles.push('table-layout:fixed');
        if (layout.align === 'center') styles.push('margin-left:auto', 'margin-right:auto');
        if (layout.align === 'right') styles.push('margin-left:auto');
        if (layout.align === 'left') styles.push('margin-right:auto');
        // Preserve column ratios when an explicit fixed width exceeds the available space.
        const relative = layout.width?.unit === 'twips' && layout.fixedLayout &&
            layout.columns.every(value => between(value, 1, 31_680));
        const total = relative && layout.columns.reduce((sum, value) => sum + value, 0);
        const columns = layout.columns.map(column => ['col', {
            style: total ? `width:${100 * column / total}%` : widthStyle({ value: column, unit: 'twips' }),
        }]);
        const occupiedUntil = [];
        const canEditStructure = editable && layout.canEditStructure === true;
        const tableIndex = layout.tableIndex ?? 0;
        const rows = layout.rows.map((row, rowIndex) => {
            const header = row.header === true;
            const height = twips(row.heightTwips);
            let column = 0;
            return ['tr', { 'data-word-cant-split': row.cantSplit === true ? '' : null,
                style: height ? `height:${height}` : null }, ...row.cells.map(cell => {
                const attrs = cellAttributes(cell, header);
                // Readers and writers use the same grid coordinates for shared selections.
                while (occupiedUntil[column] > rowIndex) column++;
                attrs['data-row'] = rowIndex;
                attrs['data-column'] = column;
                const width = attrs.colspan ?? 1;
                for (let offset = 0; offset < width; offset++)
                    occupiedUntil[column + offset] = rowIndex + (attrs.rowspan ?? 1);
                column += width;
                if (canEditStructure) {
                    const hasObjectEdit = cell.paragraphs.some(p => p.tableParagraph != null &&
                        (p.canEditText === true || p.picture?.canEdit === true));
                    Object.assign(attrs, { 'data-word-cell': '', 'data-table-index': tableIndex,
                        tabindex: hasObjectEdit ? -1 : 0, 'aria-keyshortcuts': objectMenuShortcuts });
                }
                return [header ? 'th' : 'td', attrs, ...cellContent(cell)];
            })];
        });
        const children = columns.length ? [['colgroup', ...columns]] : [];
        const firstBody = layout.rows.findIndex(row => row.header !== true);
        const headerCount = firstBody === -1 ? rows.length : firstBody;
        // A row span across sections would end at the last row of the thead.
        const separateHeader = headerCount > 0 && !layout.rows.slice(0, headerCount).some((row, index) =>
            row.cells.some(cell => index + (spanAttribute(cell.rowSpan, 512) ?? 1) > headerCount));
        if (separateHeader) children.push(['thead', ...rows.slice(0, headerCount)]);
        children.push(['tbody', ...(separateHeader ? rows.slice(headerCount) : rows)]);
        return ['table', { class: 'word-table', style: css(styles) }, ...children];
    }

    return renderTable(table);
}
