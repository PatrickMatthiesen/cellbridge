import { emuPerPoint, tableLayoutTarget, validLineSize } from './shapes.js';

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
    const minWidth = Math.min(8, shape.width);
    const minHeight = Math.min(8, shape.height);
    if (shape.groupMatrix) {
        const { a, b, c, d } = shape.groupMatrix;
        const determinant = a * d - b * c;
        const localX = (d * dx - c * dy) / determinant;
        const localY = (a * dy - b * dx) / determinant;
        const width = Math.max(minWidth, shape.width + horizontal * localX);
        const height = Math.max(minHeight, shape.height + vertical * localY);
        const left = horizontal < 0 ? shape.width - width : 0;
        const top = vertical < 0 ? shape.height - height : 0;
        return { width, height, x: shape.x + a * left + c * top, y: shape.y + b * left + d * top };
    }
    const angle = (shape.drawing?.rotation ?? 0) * Math.PI / 180;
    const cos = Math.cos(angle), sin = Math.sin(angle);
    const width = Math.max(minWidth, shape.width + horizontal * (dx * cos + dy * sin));
    const height = Math.max(minHeight, shape.height + vertical * (-dx * sin + dy * cos));
    const centerX = horizontal * (width - shape.width) / 2;
    const centerY = vertical * (height - shape.height) / 2;
    return { width, height, x: shape.x + centerX * cos - centerY * sin + (shape.width - width) / 2,
        y: shape.y + centerX * sin + centerY * cos + (shape.height - height) / 2 };
}

export function lineEndpointChange(shape, end, dx, dy, deck) {
    const { drawing, width, height, groupMatrix } = shape;
    const angle = drawing.rotation * Math.PI / 180;
    const cos = Math.cos(angle), sin = Math.sin(angle);
    const sx = drawing.flipHorizontal ? -1 : 1, sy = drawing.flipVertical ? -1 : 1;
    const { a, b, c, d } = groupMatrix ?? { a: cos * sx, b: sin * sx, c: -sin * sy, d: cos * sy };
    const vx = a * width + c * height, vy = b * width + d * height;
    const startX = groupMatrix ? shape.x : shape.x + (width - vx) / 2;
    const startY = groupMatrix ? shape.y : shape.y + (height - vy) / 2;
    const moveStart = end === 'start';
    const movingX = moveStart ? startX : startX + vx, movingY = moveStart ? startY : startY + vy;
    const anchorX = moveStart ? startX + vx : startX, anchorY = moveStart ? startY + vy : startY;
    const x = Math.max(0, Math.min(deck.width, movingX + dx));
    const y = Math.max(0, Math.min(deck.height, movingY + dy));
    if (x === movingX && y === movingY) return { preview: shape };

    // Locked lines can scale along their existing axis without changing the reflections.
    const direction = moveStart ? -1 : 1;
    const alongAxis = drawing.canResizeLineAlongAxis === true;
    const scale = alongAxis ? direction * ((x - anchorX) * vx + (y - anchorY) * vy) / (vx * vx + vy * vy) : 1;
    if (scale <= 0) return;
    // For free endpoints, the signs of the local vector determine the reflections.
    const determinant = a * d - b * c;
    const localX = alongAxis ? width * scale : direction * (d * (x - anchorX) - c * (y - anchorY)) / determinant;
    const localY = alongAxis ? height * scale : direction * (a * (y - anchorY) - b * (x - anchorX)) / determinant;
    if (!Number.isFinite(localX + localY) || !validLineSize(Math.abs(localX), Math.abs(localY))) return;
    const w = Math.round(Math.abs(localX) * emuPerPoint) / emuPerPoint;
    const h = Math.round(Math.abs(localY) * emuPerPoint) / emuPerPoint;
    if (alongAxis && (w === width && h === height || width > 0 && w === 0 || height > 0 && h === 0))
        return { preview: shape };
    const fx = w && localX < 0 ? -1 : 1, fy = h && localY < 0 ? -1 : 1;
    const nextDrawing = { ...drawing, flipHorizontal: sx * fx < 0, flipVertical: sy * fy < 0 };
    const preview = { ...shape, width: w, height: h, drawing: nextDrawing };
    const nextVx = a * fx * w + c * fy * h, nextVy = b * fx * w + d * fy * h;
    const nextStartX = anchorX - (moveStart ? nextVx : 0), nextStartY = anchorY - (moveStart ? nextVy : 0);
    if (groupMatrix) {
        preview.x = nextStartX;
        preview.y = nextStartY;
        preview.groupMatrix = { a: a * fx, b: b * fx, c: c * fy, d: d * fy };
    } else {
        preview.x = nextStartX + (nextVx - w) / 2;
        preview.y = nextStartY + (nextVy - h) / 2;
    }
    const edit = alongAxis ? transformEdit(shape, { x: preview.x, y: preview.y, width: w, height: h }, .5 / emuPerPoint) :
        { kind: 'lineEndpoint', shape: shape.id, lineEndpoint: { end, x, y } };
    return { preview, edit };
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
