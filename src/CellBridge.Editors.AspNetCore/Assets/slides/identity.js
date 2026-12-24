export function refreshedIndex(previousSlide, previousIndex, slides) {
    const slideId = previousSlide?.slideId;
    return slideId == null ? previousIndex : slides.findIndex(slide => slide.slideId === slideId);
}

export function refreshedShape(previousSlide, nextSlide, shape) {
    if (!nextSlide) return;
    if (nextSlide.shapes.includes(shape)) return shape;
    if (shape.id > 0) return nextSlide.shapes.find(next => next.id === shape.id && sameGroupPath(shape, next));
    if (shape.role == null || previousSlide.slideId == null || nextSlide.slideId !== previousSlide.slideId) return;

    const matches = nextSlide.shapes.filter(next => next.role === shape.role);
    if (matches.length === 1) return matches[0];
}

export function sameGroupPath(local, remote) {
    return JSON.stringify(local.groupPath ?? null) === JSON.stringify(remote.groupPath ?? null);
}

export function sameShape(local, remote) {
    return remote && local.id === remote.id && local.x === remote.x && local.y === remote.y &&
        local.link === remote.link && local.canEditLink === remote.canEditLink &&
        local.canAddText === remote.canAddText && local.canEditTextBox === remote.canEditTextBox &&
        local.width === remote.width && local.height === remote.height && local.role === remote.role &&
        JSON.stringify(local.drawing) === JSON.stringify(remote.drawing) &&
        JSON.stringify(local.groupMatrix) === JSON.stringify(remote.groupMatrix) &&
        sameGroupPath(local, remote) &&
        JSON.stringify(local.textBox) === JSON.stringify(remote.textBox) &&
        JSON.stringify(local.chart) === JSON.stringify(remote.chart) &&
        JSON.stringify(local.chartLabelEdits ?? null) === JSON.stringify(remote.chartLabelEdits ?? null) &&
        JSON.stringify(local.chartSeriesEdits ?? null) === JSON.stringify(remote.chartSeriesEdits ?? null) &&
        JSON.stringify(local.chartSeriesIds ?? null) === JSON.stringify(remote.chartSeriesIds ?? null) &&
        JSON.stringify(local.table) === JSON.stringify(remote.table) &&
        local.paragraphs.length === remote.paragraphs.length &&
        local.paragraphs.every((p, i) => p.readOnly === remote.paragraphs[i].readOnly);
}

export function slideOrder(slides) {
    const order = slides.map(({ slideId, sectionName }) => ({ slideId, sectionName }));
    if (order.every(slide => Number.isInteger(slide.slideId) && slide.slideId > 0) &&
        new Set(order.map(slide => slide.slideId)).size === order.length) return order;
}

export function historySlide(slides, id) {
    return slides.filter(slide => slide.slideId === id).length === 1 ?
        slides.findIndex(slide => slide.slideId === id) : -1;
}

export function historyShape(slides, action) {
    const slide = historySlide(slides, action.slideId);
    if (slide < 0) return {};
    const matches = slides[slide].shapes.filter(shape => shape.id === action.shape);
    return { slide, shape: matches.length === 1 && sameGroupPath(matches[0], action) ? matches[0] : undefined };
}
