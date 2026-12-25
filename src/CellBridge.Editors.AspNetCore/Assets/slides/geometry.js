import { tableLayoutTarget, validLineSize } from './shapes.js';

export function slidePoint(event, canvas, deck) {
    const { left, top, width, height } = canvas.getBoundingClientRect();
    if (!width || !height) return;
    return {
        x: Math.max(0, Math.min(deck.width, (event.clientX - left) * deck.width / width)),
        y: Math.max(0, Math.min(deck.height, (event.clientY - top) * deck.height / height)),
    };
}

export function transformBounds(shape, edge, dx, dy) {
    if (edge === 'move') return { x: shape.x + dx, y: shape.y + dy };
    const horizontal = edge.includes('w') ? -1 : Number(edge.includes('e'));
    const vertical = edge.includes('n') ? -1 : Number(edge.includes('s'));
    const line = shape.drawing?.geometry === 'line';
    const minWidth = line ? 0 : Math.min(8, shape.width);
    const minHeight = line ? 0 : Math.min(8, shape.height);
    if (shape.groupMatrix) {
        const { a, b, c, d } = shape.groupMatrix;
        const determinant = a * d - b * c;
        const localX = (d * dx - c * dy) / determinant;
        const localY = (a * dy - b * dx) / determinant;
        const width = Math.max(minWidth, shape.width + horizontal * localX);
        const height = Math.max(minHeight, shape.height + vertical * localY);
        if (line && !validLineSize(width, height)) return {};
        const left = horizontal < 0 ? shape.width - width : 0;
        const top = vertical < 0 ? shape.height - height : 0;
        return { width, height, x: shape.x + a * left + c * top, y: shape.y + b * left + d * top };
    }
    const angle = (shape.drawing?.rotation ?? 0) * Math.PI / 180;
    const cos = Math.cos(angle), sin = Math.sin(angle);
    const width = Math.max(minWidth, shape.width + horizontal * (dx * cos + dy * sin));
    const height = Math.max(minHeight, shape.height + vertical * (-dx * sin + dy * cos));
    if (line && !validLineSize(width, height)) return {};
    const centerX = horizontal * (width - shape.width) / 2;
    const centerY = vertical * (height - shape.height) / 2;
    return { width, height, x: shape.x + centerX * cos - centerY * sin + (shape.width - width) / 2,
        y: shape.y + centerX * sin + centerY * cos + (shape.height - height) / 2 };
}

export function alignmentAnchors(shape) {
    const { x, y, width, height, groupMatrix } = shape;
    if (groupMatrix) {
        const { a, b, c, d } = groupMatrix;
        const projection = (origin, first, second) => [
            origin + Math.min(0, first) + Math.min(0, second),
            origin + (first + second) / 2,
            origin + Math.max(0, first) + Math.max(0, second),
        ];
        return [projection(x, a * width, c * height), projection(y, b * width, d * height)];
    }
    const angle = (shape.drawing?.rotation ?? 0) * Math.PI / 180;
    const cos = Math.abs(Math.cos(angle)), sin = Math.abs(Math.sin(angle));
    const cx = x + width / 2, cy = y + height / 2;
    const halfWidth = (width * cos + height * sin) / 2, halfHeight = (width * sin + height * cos) / 2;
    return [[cx - halfWidth, cx, cx + halfWidth], [cy - halfHeight, cy, cy + halfHeight]];
}

export function selectionBounds(shapes) {
    const anchors = shapes.map(alignmentAnchors);
    const x = Math.min(...anchors.map(anchor => anchor[0][0]));
    const y = Math.min(...anchors.map(anchor => anchor[1][0]));
    return { x, y, width: Math.max(...anchors.map(anchor => anchor[0][2])) - x,
        height: Math.max(...anchors.map(anchor => anchor[1][2])) - y };
}

export function transformEdit(shape, bounds, minimumDelta = 0) {
    const changes = Object.entries(bounds).filter(([key, value]) => value !== shape[key] &&
        Math.abs(shape[key] - value) >= minimumDelta);
    return changes.length ? { kind: 'transform', shape: shape.id,
        ...tableLayoutTarget(shape), ...Object.fromEntries(changes) } : null;
}

export function moveObjectsEdit(shapes, positions) {
    if (positions.some(({ x, y }, i) => Math.abs(x - shapes[i].x) >= .00008 || Math.abs(y - shapes[i].y) >= .00008))
        return { kind: 'moveObjects', positions: positions.map(({ x, y }, i) => ({ shape: shapes[i].id, x, y })) };
}
