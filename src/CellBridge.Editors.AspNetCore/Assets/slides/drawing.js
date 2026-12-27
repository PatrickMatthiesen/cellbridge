import { isDocumentImage } from '../editor-images.js';
import { distributedAlignments, justifiedAlignments } from './paragraphs.js';
import { interaction, model, selection } from './state.js';

const svgNamespace = 'http://www.w3.org/2000/svg';

const polygons = {
    triangle: [[.5, 0], [1, 1], [0, 1]],
    rtTriangle: [[0, 0], [1, 1], [0, 1]],
    diamond: [[.5, 0], [1, .5], [.5, 1], [0, .5]],
    chevron: [[0, 0], [.75, 0], [1, .5], [.75, 1], [0, 1], [.25, .5]],
    parallelogram: [[.25, 0], [1, 0], [.75, 1], [0, 1]],
    hexagon: [[.25, 0], [.75, 0], [1, .5], [.75, 1], [.25, 1], [0, .5]],
};
const dashes = {
    dot: [1, 3], dash: [4, 3], lgDash: [8, 3], dashDot: [4, 3, 1, 3],
    lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3],
    sysDash: [3, 1], sysDot: [1, 1], sysDashDot: [3, 1, 1, 1], sysDashDotDot: [3, 1, 1, 1, 1, 1],
};
let markerId = 0;

export function layout(element, shape) {
    const percent = value => String(100 * value) + '%';
    const matrix = shape.groupMatrix;
    Object.assign(element.style, {
        left: percent(shape.x / model.deck.width), top: percent(shape.y / model.deck.height),
        width: percent(shape.width / model.deck.width), height: percent(shape.height / model.deck.height),
        transformOrigin: matrix ? '0 0' : '',
        transform: matrix ? `matrix(${matrix.a}, ${matrix.b}, ${matrix.c}, ${matrix.d}, 0, 0)` :
            shape.drawing ? `rotate(${shape.drawing.rotation}deg) scale(${shape.drawing.flipHorizontal ? -1 : 1}, ${shape.drawing.flipVertical ? -1 : 1})` : '',
    });
}

export function slidePoints(value) {
    return String(100 * value / model.deck.width) + 'cqw';
}

export function layoutText(element, { format, typeface }) {
    if (format.list && format.list !== 'none') element.dataset.list = format.list;
    else delete element.dataset.list;
    layoutCharacters(element, format, typeface);
    layoutAlignment(element, format.align);
}

export function layoutCharacters(element, format, typeface) {
    const family = format.fontFamily || typeface;
    Object.assign(element.style, {
        fontSize: slidePoints(format.fontSize),
        letterSpacing: format.characterSpacing ? slidePoints(format.characterSpacing) : 'normal',
        fontFamily: family ? JSON.stringify(family) + ', Calibri, Carlito, "Segoe UI", sans-serif' : '',
        fontWeight: format.bold ? '700' : '400', fontStyle: format.italic ? 'italic' : 'normal',
        textDecoration: [format.underline && 'underline', format.strike && 'line-through'].filter(Boolean).join(' '),
        color: format.color,
    });
}

export function layoutAlignment(element, align) {
    element.style.textAlign = justifiedAlignments.includes(align) ? 'justify' : align;
    element.style.textAlignLast = distributedAlignments.includes(align) ? 'justify' : '';
}

export function svgElement(tag, attributes) {
    const element = document.createElementNS(svgNamespace, tag);
    for (const [name, value] of Object.entries(attributes)) element.setAttribute(name, value);
    return element;
}

export function renderPicture(drawing) {
    const source = model.deck.images?.[drawing.image];
    if (!isDocumentImage(source) && !/^data:image\/(png|jpeg|gif|webp|bmp);base64,/.test(source)) return;
    const frame = document.createElement('div');
    frame.className = 'shape-picture';
    const image = document.createElement('img');
    image.alt = drawing.altText ?? '';
    image.draggable = false;
    image.setAttribute('decoding', 'async');
    image.src = source;
    if (drawing.crop) layoutPicture(image, drawing.crop);
    frame.append(image);
    return frame;
}

export function layoutPicture(image, { left, top, right, bottom }) {
    const width = 1 - left - right, height = 1 - top - bottom;
    Object.assign(image.style, {
        left: `${-left / width * 100}%`, top: `${-top / height * 100}%`,
        width: `${100 / width}%`, height: `${100 / height}%`,
    });
}

export function lineMarker(svg, path, side, type, color) {
    const paths = { triangle: 'M 0 0 L 10 5 L 0 10 Z', stealth: 'M 0 0 L 10 5 L 0 10 L 3 5 Z',
        arrow: 'M 0 0 L 10 5 L 0 10', diamond: 'M 0 5 L 5 0 L 10 5 L 5 10 Z',
        oval: 'M 0 5 A 5 5 0 1 1 10 5 A 5 5 0 1 1 0 5' };
    if (!Object.hasOwn(paths, type)) return;
    const id = 'slide-line-marker-' + (++markerId);
    // The shaft is 2.5 marker units wide. End it where the arrowhead still covers both edges.
    const refX = type === 'triangle' || type === 'stealth' ? 7.5 : 8.75;
    const marker = svgElement('marker', { id, viewBox: '0 0 10 10', markerWidth: 4, markerHeight: 4,
        refX, refY: 5, orient: 'auto-start-reverse', overflow: 'visible' });
    const open = type === 'arrow';
    marker.append(svgElement('path', { d: paths[type], fill: open ? 'none' : color,
        stroke: open ? color : 'none', 'stroke-width': 2.5, 'stroke-linejoin': 'round' }));
    svg.append(marker);
    path.setAttribute('marker-' + side, 'url(#' + id + ')');
}

function gradientDirection({ angle, scaled }, width, height) {
    const radians = angle * Math.PI / 180;
    const x = Math.cos(radians) * (scaled ? width : 1);
    const y = Math.sin(radians) * (scaled ? height : 1);
    const length = Math.hypot(x, y);
    return [x / length, y / length];
}

function gradientFill(svg, gradient, width, height) {
    const [x, y] = gradientDirection(gradient, width, height);
    const radius = (Math.abs(x) * width + Math.abs(y) * height) / 2;
    const id = 'slide-gradient-' + (++markerId);
    const fill = svgElement('linearGradient', { id, gradientUnits: 'userSpaceOnUse',
        x1: width / 2 - x * radius, y1: height / 2 - y * radius,
        x2: width / 2 + x * radius, y2: height / 2 + y * radius });
    for (const { offset, color } of gradient.stops) {
        fill.append(svgElement('stop', { offset, 'stop-color': color }));
    }
    svg.append(fill);
    return `url(#${id})`;
}

export function backgroundGradient(gradient) {
    if (!gradient) return '';
    const [x, y] = gradientDirection(gradient, model.deck.width, model.deck.height);
    const angle = 90 + Math.atan2(y, x) * 180 / Math.PI;
    const stops = gradient.stops.map(({ offset, color }) => `${color} ${offset * 100}%`);
    return `linear-gradient(${angle}deg in srgb, ${stops.join(', ')})`;
}

export function drawingSize({ width, height, drawing }) {
    // At an axis crossing a nonzero extent can round to zero CSS pixels.
    // Give the SVG a viewport while keeping the exact line endpoints.
    return drawing.geometry === 'line' ? { width: Math.max(1, width), height: Math.max(1, height) } :
        { width: width || 1, height: height || 1 };
}

export function renderDrawing(shape, interactive = false) {
    const drawing = shape.drawing;
    if (!drawing) return;
    if (drawing.image != null) return renderPicture(drawing);
    const lineHit = interactive && drawing.geometry === 'line';
    if (!drawing.fill && !drawing.gradient && !drawing.stroke && !lineHit) return;
    if (drawing.geometry === 'custom' && !drawing.paths?.length) return;
    const { width, height } = drawingSize(shape);
    const svg = svgElement('svg', { class: 'shape-drawing', viewBox: `0 0 ${width} ${height}`, 'aria-hidden': 'true' });
    if (drawing.geometry === 'line') svg.setAttribute('preserveAspectRatio', 'none');
    svg.style.width = slidePoints(width);
    svg.style.height = slidePoints(height);
    const fill = drawing.gradient ? gradientFill(svg, drawing.gradient, width, height) : drawing.fill ?? 'none';
    const dash = drawing.customDash ?? (Object.hasOwn(dashes, drawing.dash) ? dashes[drawing.dash] : null);
    const dashArray = dash?.map(length => length * drawing.strokeWidth).join(' ');
    const connector = drawing.geometry === 'line' || /^(bent|curved)Connector[2-5]$/.test(drawing.geometry);
    if (drawing.paths?.length && drawing.cornerRadius == null) {
        for (const path of drawing.paths) {
            paint(svgElement('path', { d: path.data }), path.fill, path.stroke);
        }
    } else {
        paint(presetGeometry(shape, width, height), true, true);
    }
    if (lineHit) {
        const hit = presetGeometry(shape, width, height);
        hit.classList.add('line-hit');
        svg.append(hit);
    }
    return svg;

    function paint(geometry, filled, stroked) {
        geometry.setAttribute('fill', filled ? fill : 'none');
        geometry.setAttribute('stroke', stroked ? drawing.stroke ?? 'none' : 'none');
        geometry.setAttribute('stroke-width', drawing.strokeWidth);
        if (dashArray) geometry.setAttribute('stroke-dasharray', dashArray);
        if (connector && stroked && drawing.stroke) {
            lineMarker(svg, geometry, 'start', drawing.head, drawing.stroke);
            lineMarker(svg, geometry, 'end', drawing.tail, drawing.stroke);
        }
        svg.append(geometry);
    }
}

export function presetGeometry(shape, width, height) {
    const { geometry } = shape.drawing;
    if (geometry === 'line') {
        return svgElement('line', { x1: 0, y1: 0, x2: shape.width, y2: shape.height });
    }
    if (geometry === 'ellipse') {
        return svgElement('ellipse', { cx: width / 2, cy: height / 2, rx: width / 2, ry: height / 2 });
    }
    if (geometry === 'rightArrow') {
        const neck = width - Math.min(width, height) / 2, top = height / 4, bottom = 3 * top;
        const points = `0,${top} ${neck},${top} ${neck},0 ${width},${height / 2} ${neck},${height} ${neck},${bottom} 0,${bottom}`;
        return svgElement('polygon', { points });
    }
    if (Object.hasOwn(polygons, geometry)) {
        const points = polygons[geometry].map(([x, y]) => `${x * width},${y * height}`).join(' ');
        return svgElement('polygon', { points });
    }
    const radius = geometry === 'roundRect' ? Math.min(width, height) * (shape.drawing.cornerRadius ?? 16.667) / 100 : 0;
    return svgElement('rect', { width, height, rx: radius });
}

export function layoutTextBox(text, shape) {
    const { textBox } = shape;
    text.toggleAttribute('data-new-text', Boolean(shape.paragraphs[0]?.initial));
    text.toggleAttribute('data-no-wrap', textBox?.wrap === false);
    for (const field of text.querySelectorAll('textarea')) field.wrap = textBox?.wrap === false ? 'off' : 'soft';
    if (!textBox) return;
    text.style.inset = [textBox.top, textBox.right, textBox.bottom, textBox.left].map(slidePoints).join(' ');
    text.style.justifyContent = { ctr: 'safe center', b: 'safe end', just: 'space-between', dist: 'space-around' }[textBox.anchor] ?? '';
}

export function layoutFrame(shape) {
    layout(selection.frame, shape);
    const radius = selection.frame.querySelector('[data-handle="radius"]');
    if (radius) {
        // Thumb travel equals the maximum radius, half the shorter side.
        radius.style.width = `calc(${50 * Math.min(shape.width, shape.height) / shape.width}% + 16px)`;
    }
    if (!shape.groupMatrix)
        selection.frame.style.transform = shape.drawing?.rotation ? `rotate(${shape.drawing.rotation}deg)` : '';
    for (const handle of selection.frame.querySelectorAll('[data-handle="line-start"], [data-handle="line-end"]')) {
        const end = handle.dataset.handle === 'line-end';
        const flipX = !shape.groupMatrix && shape.drawing.flipHorizontal === true;
        const flipY = !shape.groupMatrix && shape.drawing.flipVertical === true;
        Object.assign(handle.style, { left: end !== flipX ? '100%' : '0%',
            top: end !== flipY ? '100%' : '0%' });
    }
    const clearance = {
        n: shape.y, s: model.deck.height - shape.y - shape.height,
        w: shape.x, e: model.deck.width - shape.x - shape.width,
    };
    let moveEdge = 'n';
    for (const [edge, distance] of Object.entries(clearance)) {
        selection.frame.style.setProperty('--room-' + edge, slidePoints(distance));
        if (distance > clearance[moveEdge]) moveEdge = edge;
    }
    if (!interaction.gesture) {
        selection.frame.dataset.moveEdge = moveEdge;
        selection.frame.dataset.rotateEdge = clearance.n >= 45 || clearance.n >= clearance.s ? 'n' : 's';
    }
}
