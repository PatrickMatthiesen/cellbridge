import { model, selection } from './state.js';

export const insertion = ['insertShape', 'insertImage', 'tableInsert', 'insertChart'];
export const boundsKeys = ['x', 'y', 'width', 'height'];
export const emuPerPoint = 12700;
export const objectSelectionLimit = 64;
export const copyUnavailable = 'Select one editable top-level text box, simple shape, line, picture, or table to copy.';

export function canArrange() {
    return Boolean(selection.shape && !selection.shape.chart && !selection.shape.groupPath && !selection.shape.table?.textOnly);
}

export function canDeleteObject() {
    const shape = selection.shape;
    return shape?.chart ? shape.canDeleteChart === true && !shape.groupPath : canArrange();
}

export function canEditObjectBounds(shape) {
    return shape && !shape.table && (canTransform(shape, 'move') || canTransform(shape, 'e'));
}

export function canChangeTableLayout(shape) {
    return shape?.table?.canEdit && (!shape.table.textOnly ||
        shape.table.canSeparateObjects && model.deck.slides[model.index]?.slideId > 0);
}

export function tableLayoutTarget(shape) {
    return shape.table?.textOnly && canChangeTableLayout(shape) ? { type: 'table', slideId: model.deck.slides[model.index].slideId } : {};
}

export function canSizeTable(shape) {
    return canChangeTableLayout(shape) && !shape.groupPath && !shape.groupMatrix &&
        !shape.drawing?.rotation && !shape.drawing?.flipHorizontal && !shape.drawing?.flipVertical &&
        shape.table.rows.every(row => row.cells.every(cell => cell.colSpan === 1 && cell.rowSpan === 1));
}

export function canAddShapeText(shape) {
    return shape?.canAddText === true && !shape.table && !shape.chart && shape.drawing?.geometry !== 'line' &&
        (!shape.paragraphs.length || shape.paragraphs.length === 1 &&
            !shape.paragraphs[0].readOnly && !shape.paragraphs[0].text);
}

export function duplicateShapeIds(slide) {
    const ids = new Set(), duplicates = new Set();
    for (const { id } of slide.shapes) {
        if (ids.has(id)) duplicates.add(id);
        ids.add(id);
    }
    return duplicates;
}

export function validLineSize(width, height) {
    // At least one extent must stay positive after PowerPoint rounds to EMUs.
    return width >= 0 && height >= 0 && Math.max(width, height) * emuPerPoint > .5;
}

function validObjectSize(shape) {
    return shape.drawing?.geometry === 'line' ? validLineSize(shape.width, shape.height) :
        shape.width > 0 && shape.height > 0;
}

export function canTransform(shape, edge) {
    if (edge === 'line-start' || edge === 'line-end')
        return shape.drawing?.canEditLineEndpoints === true || shape.drawing?.canResizeLineAlongAxis === true;
    if (shape.chart) {
        const permission = shape.chartTransform;
        if (edge === 'move') return permission?.canMove === true;
        // Pulling the top or left edge also moves the frame's origin.
        return edge !== 'rotate' && permission?.canResize === true &&
            (permission.canMove || !/[nw]/.test(edge));
    }
    if (shape.table?.textOnly) return edge === 'move' && canChangeTableLayout(shape);
    if (edge === 'rotate') return shape.drawing?.canRotate === true && !shape.groupPath;
    return edge === 'move' ? !shape.groupPath || shape.groupTransform?.canMove :
        !shape.table && validObjectSize(shape) && (!shape.groupPath || shape.groupTransform?.canResize);
}

export function canSelectTogether(shape) {
    return Number.isInteger(shape.id) && shape.id > 0 && !shape.groupPath && !shape.groupMatrix &&
        shape.chart == null && !shape.table?.textOnly && shape.table?.canEdit !== false &&
        validObjectSize(shape) && boundsKeys.every(key => Number.isFinite(shape[key]));
}

export function objectSelectionModifier(event, shape) {
    // Shift-click within the active table still extends the cell selection.
    return event.ctrlKey || event.metaKey ||
        event.shiftKey && !shape.table?.textOnly && !(shape === selection.shape && event.target.closest('td[data-row]'));
}

export function canStyleShape(shape) {
    return Boolean(shape && canSelectTogether(shape) && !shape.placeholder && !shape.table &&
        shape.drawing?.image == null && !/^(?:line|straightConnector|bentConnector|curvedConnector)/.test(shape.drawing?.geometry));
}

export function canStyleOutline(shape) {
    return shape?.drawing?.canEditLineStyle === true && canSelectTogether(shape);
}

export function canStyleLine(shape) {
    return shape?.drawing?.geometry === 'line' && canStyleOutline(shape);
}

export function canPaint(kind, shape) {
    if (kind === 'shapeFill') return canEditGradient(shape) || canStyleShape(shape) && !shape.drawing?.gradient;
    return kind === 'background' || canStyleShape(shape) || canStyleLine(shape);
}

export function canEditGradient(shape) {
    return shape?.drawing?.canEditGradient === true && model.deck.slides[model.index].slideId > 0;
}

export function canFlip(shape) {
    return shape?.drawing?.canFlip === true && model.deck.slides[model.index].slideId > 0;
}

export function canCopyObject(shape) {
    if (!shape || !canSelectTogether(shape) || shape.placeholder) return false;
    if (shape.table) return shape.table.canCopy === true;
    if (shape.drawing?.image != null || shape.drawing?.canCopyLine) return true;
    return canStyleShape(shape) && shape.drawing?.geometry !== 'custom' &&
        shape.paragraphs.every(paragraph => !paragraph.readOnly);
}

export function canEditPicture(shape) {
    return shape?.drawing?.canEditPicture === true && shape.drawing.image != null &&
        !shape.groupPath && !shape.groupMatrix && validObjectSize(shape);
}
