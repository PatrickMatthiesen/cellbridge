import { notesField } from './dom.js';
import { characterFormatKeys, colorHex, supportedAlignments, tablePaintHex } from './paragraphs.js';
import { model } from './state.js';

function validTableCellStyle(cell) {
    const validPaint = value => value == null || typeof value === 'string' && tablePaintHex.test(value);
    const validBold = value => value == null || typeof value === 'boolean';
    if (![cell.fill, cell.border, cell.textColor].every(validPaint) || !validBold(cell.bold) ||
        !validFormat(cell.format, tablePaintHex) || !validBold(cell.formatReadOnly) || !validBold(cell.fillReadOnly) ||
        cell.borderColors != null && (!Array.isArray(cell.borderColors) || cell.borderColors.length !== 4 ||
            !cell.borderColors.every(validPaint))) return false;
    if (cell.paragraphs != null) {
        if (!Array.isArray(cell.paragraphs)) return false;
        let start = 0;
        for (const paragraph of cell.paragraphs) {
            if (paragraph?.start !== start || !Number.isInteger(paragraph.length) || paragraph.length < 0 ||
                !supportedAlignments.includes(paragraph.align)) return false;
            const end = start + paragraph.length;
            if (end !== cell.text.length && cell.text[end] !== '\n') return false;
            start = end + 1;
        }
        if (start !== cell.text.length + 1) return false;
    }
    if (cell.textRuns == null) return true;
    let end = 0;
    return Array.isArray(cell.textRuns) && cell.textRuns.every(run => {
        if (!Number.isInteger(run?.start) || run.start < end || !Number.isInteger(run.length) ||
            run.length < 1 || run.start + run.length > cell.text.length || !validPaint(run.color) ||
            !validBold(run.bold) || !validFormat(run.format, tablePaintHex)) return false;
        end = run.start + run.length;
        return true;
    });
}

function validTable(table) {
    return table == null || typeof table.canEdit === 'boolean' &&
        (table.textOnly == null || typeof table.textOnly === 'boolean') &&
        (table.canSeparateObjects == null || typeof table.canSeparateObjects === 'boolean') &&
        (table.canCopy == null || typeof table.canCopy === 'boolean') &&
        Array.isArray(table.columns) && table.columns.length > 0 &&
        table.columns.every(width => Number.isFinite(width) && width > 0) &&
        Array.isArray(table.rows) && table.rows.length > 0 &&
        table.rows.every((row, i) => Number.isFinite(row?.height) && row.height > 0 &&
            Array.isArray(row.cells) && row.cells.every(cell =>
                Number.isInteger(cell?.column) && cell.column >= 0 &&
                Number.isInteger(cell.colSpan) && cell.colSpan > 0 && cell.column + cell.colSpan <= table.columns.length &&
                Number.isInteger(cell.rowSpan) && cell.rowSpan > 0 && i + cell.rowSpan <= table.rows.length &&
                typeof cell.text === 'string' && validTableCellStyle(cell)));
}

function validShape(shape) {
    return Number.isInteger(shape?.id) &&
        [shape.x, shape.y, shape.width, shape.height, shape.fontSize].every(Number.isFinite) &&
        (shape.groupMatrix == null ? shape.groupPath == null && shape.groupTransform == null :
            [shape.groupMatrix.a, shape.groupMatrix.b, shape.groupMatrix.c, shape.groupMatrix.d].every(Number.isFinite) &&
            (shape.groupTransform == null || typeof shape.groupTransform.canMove === 'boolean' &&
                typeof shape.groupTransform.canResize === 'boolean') &&
            Array.isArray(shape.groupPath) && shape.groupPath.length > 0 &&
            shape.groupPath.every(id => Number.isInteger(id) && id > 0 && id <= 0xffffffff)) &&
        validTable(shape.table) && Array.isArray(shape.paragraphs) && shape.paragraphs.every(paragraph =>
            typeof paragraph?.text === 'string' && typeof paragraph.readOnly === 'boolean' &&
            (paragraph.mixed == null || typeof paragraph.mixed === 'boolean') &&
            (paragraph.formatFingerprint == null || typeof paragraph.formatFingerprint === 'string') &&
            (paragraph.mixedProperties == null || Array.isArray(paragraph.mixedProperties) &&
                paragraph.mixedProperties.every(key => characterFormatKeys.includes(key))) &&
            validFormat(paragraph.format));
}

function validFormat(format, paint = colorHex) {
    return format == null || typeof format === 'object' && !Array.isArray(format) &&
        (format.bold == null || typeof format.bold === 'boolean') &&
        (format.italic == null || typeof format.italic === 'boolean') &&
        (format.underline == null || typeof format.underline === 'boolean') &&
        (format.strike == null || typeof format.strike === 'boolean') &&
        (format.list == null || ['bullet', 'number', 'none'].includes(format.list)) &&
        (format.fontFamily == null || typeof format.fontFamily === 'string') &&
        (format.fontSize == null || Number.isFinite(format.fontSize) && format.fontSize > 0) &&
        (format.characterSpacing == null || Number.isFinite(format.characterSpacing)) &&
        (format.color == null || typeof format.color === 'string' && paint.test(format.color)) &&
        (format.align == null || supportedAlignments.includes(format.align));
}

export async function request(options, previousImages = model.revisionImages) {
    const headers = { Accept: 'application/json', ...options?.headers };
    if (previousImages) headers['X-CellBridge-Image-Digest'] = previousImages.digest;
    const response = await fetch(document.body.dataset.apiUrl, {
        cache: 'no-store', credentials: 'same-origin', ...options, headers,
        redirect: options?.method === 'POST' ? 'manual' : 'follow',
    });
    const data = await response.json().catch(() => null);
    if (response.ok && data?.imagesReused === true) {
        if (!previousImages || data.imageDigest !== previousImages.digest || !data.deck || data.deck.images != null) {
            throw new Error('The server returned invalid presentation pictures.');
        }
        data.deck.images = previousImages.urls;
    }
    if (!response.ok || typeof data?.name !== 'string' || !Array.isArray(data.deck?.slides)
        || !Number.isFinite(data.deck.width) || data.deck.width <= 0
        || !Number.isFinite(data.deck.height) || data.deck.height <= 0
        || !data.deck.slides.every(slide => Array.isArray(slide?.shapes) && slide.shapes.every(validShape) &&
            (slide.sectionName == null || typeof slide.sectionName === 'string') &&
            (slide.notes == null || Number.isInteger(slide.slideId) && slide.slideId > 0 &&
                typeof slide.notes.text === 'string' && slide.notes.text.length <= notesField.element.maxLength &&
                (slide.notes.readOnly == null || typeof slide.notes.readOnly === 'boolean')))
        || (data.presenceScope != null && typeof data.presenceScope !== 'string')
        || (data.canWrite !== undefined && typeof data.canWrite !== 'boolean')
        || typeof data.csrfToken !== 'string' || typeof data.version !== 'string' || typeof data.canEdit !== 'boolean') {
        throw Object.assign(new Error(data?.error || 'The server did not return a presentation.'), { status: response.status });
    }
    return data;
}

export function postSlideEdit(attempt, edit, restore) {
    const body = JSON.stringify({ version: model.version, history: model.historyToken, ...(restore ? { restore } : { edit }) });
    return postRevision(attempt, body);
}

export function postRevision(attempt, body) {
    const headers = { 'Content-Type': 'application/json', 'X-CellBridge-CSRF': model.csrfToken };
    const previousImages = model.revisionImages;
    return attempt.post(() => request({ method: 'POST', headers, body }, previousImages));
}
