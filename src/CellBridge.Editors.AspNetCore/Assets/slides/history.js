import { chartEdits, chartValue, seriesStyle } from './chart-data.js';
import { historyShape, historySlide, refreshedShape, slideOrder } from './identity.js';
import { boundsKeys, canSelectTogether, insertion, objectSelectionLimit } from './shapes.js';
import { model } from './state.js';
import { showError } from './status.js';

export const history = [];
export const future = [];

export function record(action, position = history.length) {
    if (action.paragraph) {
        // The object can disappear until a package restore brings back this exact slide.
        const slide = model.deck.slides[action.slide];
        const shape = slide.shapes.find(shape => shape.paragraphs.includes(action.paragraph));
        action.slideId = slide.slideId;
        action.shape = { id: shape.id, role: shape.role, groupPath: shape.groupPath };
        action.paragraphIndex = shape.paragraphs.indexOf(action.paragraph);
    }
    future.length = 0;
    history.splice(position, 0, action);
    if (history.length > 200) history.shift();
}

export function trimRestoreHistory() {
    for (const stack of [history, future]) {
        const last = stack.findLastIndex(action => action.restore);
        if (last >= 0) stack.splice(0, last + 1);
    }
}

// Only the local gestures up to the next restore belong to this version of the deck.
// Older entries may refer to a slide or shape that is currently deleted.
export function bindTextHistory(stack) {
    for (let i = stack.length - 1; i >= 0 && !stack[i].restore; i--) {
        const action = stack[i];
        const slide = model.deck.slides[action.slide];
        const shape = refreshedShape(action.slideId == null ? slide : action, slide, action.shape);
        const paragraph = shape?.paragraphs[action.paragraphIndex];
        if (!paragraph || paragraph.readOnly || action.slideId != null && slide.slideId !== action.slideId) {
            stack.splice(0, i + 1);
            break;
        }
        action.paragraph = paragraph;
    }
}

export function movableObjects(slide, ids) {
    if (!slide || ids.length < 2 || ids.length > objectSelectionLimit || new Set(ids).size !== ids.length) return;
    const shapes = ids.map(id => {
        const matches = slide.shapes.filter(shape => shape.id === id);
        if (matches.length === 1 && canSelectTogether(matches[0])) return matches[0];
    });
    if (shapes.every(Boolean)) return shapes;
}

function objectPositions(slide, ids) {
    return movableObjects(slide, ids)?.map(({ id, x, y }) => ({ shape: id, x, y }));
}

function samePositions(positions, expected, tolerance = 1e-8) {
    return positions && positions.length === expected.length && positions.every(({ shape, x, y }, i) =>
        shape === expected[i].shape && Math.abs(x - expected[i].x) < tolerance && Math.abs(y - expected[i].y) < tolerance);
}

function sameBounds(shape, bounds) {
    return shape && boundsKeys.every(key => Math.abs(shape[key] - bounds[key]) < 1e-8);
}

export function historyView(action, redo, slides) {
    const current = redo ? action.before : action.after;
    const target = redo ? action.after : action.before;
    if (action.edit === 'slideMove' && current && target) {
        if (JSON.stringify(slideOrder(slides)) !== JSON.stringify(current)) return;
        return { kind: action.edit, slide: current.findIndex(item => item.slideId === action.slideId),
            target: target.findIndex(item => item.slideId === action.slideId) };
    }
    if (action.edit === 'moveObjects') {
        const slide = historySlide(slides, action.slideId);
        const positions = objectPositions(slides[slide], current.map(position => position.shape));
        if (!samePositions(positions, current)) return;
        return slide === model.index ? { kind: action.edit, slide, positions: target } : { kind: 'restore' };
    }
    if (action.edit === 'transform' && action.before) {
        const { slide, shape } = historyShape(slides, action);
        if (!sameBounds(shape, current)) return;
        return slide === model.index ? { kind: action.edit, slide, shape: action.shape } : { kind: 'restore' };
    }
    if (action.edit === 'renameSection' && JSON.stringify(slideOrder(slides)) !== JSON.stringify(current)) return;
    if (chartEdits.includes(action.edit) && !chartMatches(slides, action, current)) return;
    if (redo && (insertion.includes(action.edit) || action.edit === 'copyObject') ||
        !redo && ['deleteObject', 'tableDelete'].includes(action.edit)) {
        return { kind: 'restore', addedObject: true };
    }
    // Keep the user's current slide if they navigated away after inserting or deleting.
    const from = redo ? action.previousIndex : action.nextIndex;
    const to = redo ? action.nextIndex : action.previousIndex;
    return { kind: 'restore', target: model.index === from ? to : undefined };
}

export function transformState(shape) {
    return Object.fromEntries(boundsKeys.map(key => [key, shape[key]]));
}

export function chartMatches(slides, action, expected) {
    const actual = chartValue(slides, action);
    return actual !== undefined && (action.edit === 'chartSeries'
        ? JSON.stringify(actual) === JSON.stringify(expected) : actual === expected);
}

export function chartAction(edit, previous) {
    const { slideId, series, ...changes } = edit[edit.kind];
    const shape = previous[edit.slide]?.shapes.find(shape => shape.id === edit.shape);
    const address = { edit: edit.kind, slideId, series, shape: edit.shape, groupPath: shape?.groupPath };
    if (edit.kind === 'chartSeries') {
        const initial = seriesStyle(shape, series);
        return { ...address, before: initial, after: { ...initial, ...changes } };
    }
    return { ...address, point: changes.point, before: changes.expected, after: changes.text ?? changes.value };
}

export function retainHistory() {
    bindTextHistory(history);
    bindTextHistory(future);
}

export function recordAuthoring(edit, previous, saved, previousIndex) {
    const slide = previous[edit.slide];
    const action = { edit: edit.kind, slideId: slide?.slideId, restore: model.historyToken };
    if (chartEdits.includes(edit.kind)) {
        Object.assign(action, chartAction(edit, previous));
    } else if (edit.kind === 'transform' && action.slideId > 0) {
        const shape = slide.shapes.find(shape => shape.id === edit.shape);
        Object.assign(action, { shape: edit.shape, groupPath: shape?.groupPath });
        const before = historyShape(previous, action).shape;
        const after = historyShape(saved, action).shape;
        if (before && after) {
            if (sameBounds(after, before)) return retainHistory();
            action.before = transformState(before);
            action.after = transformState(after);
        }
    } else if (edit.kind === 'moveObjects') {
        const ids = edit.positions.map(position => position.shape);
        const before = objectPositions(previous[historySlide(previous, action.slideId)], ids);
        const after = objectPositions(saved[historySlide(saved, action.slideId)], ids);
        if (!Number.isInteger(action.slideId) || action.slideId <= 0 ||
            !before || !samePositions(after, edit.positions, .00008)) {
            throw Object.assign(new Error('The saved result did not match the requested object positions.'), { status: 409 });
        }
        if (samePositions(after, before)) return retainHistory();
        Object.assign(action, { before, after });
    } else if (edit.kind === 'slideMove' || edit.kind === 'renameSection') {
        action.before = slideOrder(previous);
        action.after = slideOrder(saved);
    } else if (['slideInsert', 'slideDuplicate', 'slideDelete'].includes(edit.kind)) {
        Object.assign(action, { previousIndex, nextIndex: model.index });
    } else if (!slide?.hasUnsupportedContent && ['bringForward', 'sendBackward', 'bringToFront', 'sendToBack'].includes(edit.kind) &&
        JSON.stringify(slide.shapes.map(shape => shape.id)) === JSON.stringify(saved[edit.slide]?.shapes.map(shape => shape.id))) {
        return retainHistory();
    }
    if (model.historyToken) {
        record(action);
        return action;
    }
    historyUnavailable();
}

export function historyUnavailable(position = history.length) {
    history.splice(0, position);
    future.length = 0;
    showError('The presentation was saved, but Undo is unavailable for this change.', false);
}
