(() => {
    'use strict';

    const byId = id => document.getElementById(id);
    const canvas = byId('canvas');
    const stage = canvas.parentElement;
    const rail = byId('thumbnails');
    const status = byId('save-status');
    const formatTools = byId('paragraph-tools');
    const sizeInput = byId('font-size');
    const colorInput = byId('text-color');
    const findButton = byId('find');
    const findBar = byId('find-bar');
    const findText = byId('find-text');
    const findResult = byId('find-result');
    const findPrevious = byId('find-previous');
    const findNext = byId('find-next');
    const mixedHint = byId('format-mixed');
    const slideActions = byId('slide-actions');
    const objectActions = byId('object-actions');
    const tableTools = byId('table-tools');
    const tableActions = byId('table-actions');
    const shapeDialog = byId('shape-dialog');
    const tableDialog = byId('table-dialog');
    const cellDialog = byId('cell-dialog');
    mixedHint.title = 'Formatting applies to the whole paragraph. After a mixed property is changed and saved, Undo cannot restore its original values.';
    const marks = ['bold', 'italic'].map(byId);
    const alignments = [...formatTools.querySelectorAll('[data-align]')];
    const characterFormatKeys = ['bold', 'italic', 'fontSize', 'color'];
    const formatKeys = [...characterFormatKeys, 'align'];
    const distributedAlignments = ['dist', 'thaiDist'];
    const justifiedAlignments = ['just', 'justLow', ...distributedAlignments];
    const supportedAlignments = ['left', 'center', 'right', ...justifiedAlignments];
    const defaultColor = '#1D2736';
    const svgNamespace = 'http://www.w3.org/2000/svg';
    const textEncoder = new TextEncoder();
    const polygons = {
        triangle: [[.5, 0], [1, 1], [0, 1]],
        rtTriangle: [[0, 0], [1, 1], [0, 1]],
        diamond: [[.5, 0], [1, .5], [.5, 1], [0, .5]],
        rightArrow: [[0, .25], [.5, .25], [.5, 0], [1, .5], [.5, 1], [.5, .75], [0, .75]],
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
    const editableSize = value => value >= 1 && value <= 400;
    const history = [];
    const future = [];
    const changed = new Set();
    const thumbnails = new Map();
    const previews = new WeakMap();
    const fields = new Map();
    const thumbnailObserver = typeof IntersectionObserver === 'function'
        ? new IntersectionObserver(observeThumbnailVisibility, { root: rail }) : null;
    let pageAway = false;
    let deck;
    let version;
    let csrfToken;
    let revisionImages;
    let mergeScope;
    let presenceScope;
    let canWrite;
    let canEdit = false;
    let index = 0;
    let savedCount = 0;
    let savingCount = 0;
    let savingMixedFormatBarrier;
    let autosaved = false;
    let failure;
    let presenting = false;
    let hideControls;
    let typing;
    let composingField;
    let activeParagraph;
    let displayedSize = '';
    const findLines = new Map();
    let findMatches = [];
    let findNumber = 0;
    let findHighlight;
    let focusBeforeFind;
    let authoring;
    let choosingImage = false;
    let pickedImage;
    let selectedShape;
    let objectFrame;
    let gesture;
    let pointerDownOnCanvas = false;
    let cellAnchor;
    let activeCell;
    const objects = new Map();
    const colorHex = /^#[0-9a-f]{6}$/i;
    const tablePaintHex = /^#[0-9a-f]{6}(?:[0-9a-f]{2})?$/i;
    const insertion = ['insertShape', 'insertImage', 'tableInsert'];

    const textDirty = () => changed.size > 0 || (deck?.slides.length ?? 0) > savedCount;
    const dirty = () => textDirty() || Boolean(authoring?.edit);
    const session = window.CellBridgeSession({ dirty, save });

    function setStatus(state, message) {
        status.dataset.state = state;
        if (status.textContent !== message) status.textContent = message;
    }

    function updateControls() {
        const last = history.at(-1);
        const committing = savingCount && (last?.append && last.slide < savingCount || last?.key === 'fontSize' && !editableSize(last.before) ||
            last === savingMixedFormatBarrier);
        byId('undo').disabled = !canEdit || authoring || !last || Boolean(committing);
        byId('redo').disabled = !canEdit || authoring || !future.length ||
            Boolean(future.at(-1)?.append && deck.slideManagementReadOnly);
        byId('save').disabled = !canEdit || !dirty() || !!savingCount || !!authoring || !!failure?.conflict || Boolean(session.recoveryMessage);
        updateAuthoringControls();
        if (savingCount || authoring) setStatus('saving', 'Saving…');
        else if (session.recoveryMessage) setStatus('error', 'Reload required');
        else if (failure) setStatus('error', failure.conflict ? 'Reload required' : 'Save failed');
        else if (!canEdit) setStatus('readonly', 'Read-only');
        else if (dirty()) setStatus('dirty', 'Unsaved changes');
        else setStatus('saved', autosaved ? 'Autosaved' : 'Saved');
    }

    function notifyChange() {
        if (!dirty() && !failure?.conflict && !session.recoveryMessage) {
            failure = null;
            byId('notice').hidden = true;
        }
        updateControls();
        refreshFind();
        session.changed();
    }

    function setText(paragraph, text) {
        paragraph.text = text;
        trackChange(paragraph);
        const preview = previews.get(paragraph);
        if (preview) preview.textContent = text;
        const field = fields.get(paragraph);
        if (field) field.parentElement.dataset.text = text;
        else {
            const line = findLines.get(paragraph);
            if (line) line.textContent = text;
        }
    }

    function currentFindMatch() {
        return findMatches.find(match => findNumber > match.start && findNumber <= match.end);
    }

    function showFindMatch(reveal = false) {
        findHighlight?.removeAttribute('data-find-match');
        const match = currentFindMatch();
        findHighlight = match?.slide === index ? findLines.get(match.paragraph) : undefined;
        findHighlight?.setAttribute('data-find-match', '');
        if (reveal) findHighlight?.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });

        const count = findMatches.at(-1)?.end ?? 0;
        findPrevious.disabled = findNext.disabled = !count;
        const message = !findText.value || findBar.hidden ? '' : !count ? 'No matches'
            : match ? 'Match ' + findNumber + ' of ' + count + ', slide ' + (match.slide + 1)
                : count === 1 ? '1 match' : count + ' matches';
        if (findResult.textContent !== message) findResult.textContent = message;
    }

    function refreshFind(reset = false) {
        if (findBar.hidden) return;
        const previous = reset ? undefined : currentFindMatch();
        const occurrence = previous ? findNumber - previous.start : 0;
        findMatches = [];
        findNumber = 0;
        if (findText.value) {
            const pattern = new RegExp(findText.value.replace(/[.*+?^$()|[\]\\{}]/g, '\\$&'), 'giu');
            let count = 0;
            for (const [slide, { shapes }] of deck.slides.entries()) {
                for (const { paragraphs } of shapes) {
                    for (const paragraph of paragraphs) {
                        const start = count;
                        while (pattern.test(paragraph.text)) count++;
                        if (count === start) continue;
                        findMatches.push({ slide, paragraph, start, end: count });
                        if (previous?.paragraph === paragraph) findNumber = Math.min(start + occurrence, count);
                    }
                }
            }
        }
        if (reset) moveFind(1);
        else showFindMatch();
    }

    function moveFind(direction) {
        if (authoring) return;
        const count = findMatches.at(-1)?.end ?? 0;
        if (count) {
            if (currentFindMatch()?.slide === index) {
                findNumber = (findNumber - 1 + direction + count) % count + 1;
            } else if (direction > 0) {
                const match = findMatches.find(match => match.slide >= index) ?? findMatches[0];
                findNumber = match.start + 1;
            } else {
                const match = findMatches.findLast(match => match.slide <= index) ?? findMatches.at(-1);
                findNumber = match.end;
            }
            const match = currentFindMatch();
            if (match.slide !== index) selectSlide(match.slide);
        }
        showFindMatch(true);
    }

    function openFind() {
        if (!deck || presenting || authoring) return;
        const opening = findBar.hidden;
        if (opening) {
            focusBeforeFind = document.activeElement;
            findBar.hidden = false;
            findButton.setAttribute('aria-expanded', 'true');
        }
        findText.focus();
        if (opening) refreshFind(true);
        findText.select();
    }

    function closeFind(restoreFocus = true) {
        if (findBar.hidden) return;
        const hadFocus = findBar.contains(document.activeElement);
        findBar.hidden = true;
        findButton.setAttribute('aria-expanded', 'false');
        findMatches = [];
        findNumber = 0;
        showFindMatch();
        if (restoreFocus && hadFocus) {
            const target = focusBeforeFind?.isConnected && focusBeforeFind !== document.body
                ? focusBeforeFind : canvas.hidden ? findButton : canvas;
            target.focus({ preventScroll: true });
        }
        focusBeforeFind = undefined;
    }

    function trackChange(paragraph) {
        if (paragraph.text !== paragraph.saved || formatKeys.some(key => formatChanged(paragraph, key))) changed.add(paragraph);
        else changed.delete(paragraph);
    }

    function formatChanged(paragraph, key) {
        return paragraph.format[key] !== paragraph.savedFormat[key] || paragraph.forceFormat.has(key);
    }

    function isMixedProperty(paragraph, key) {
        return paragraph.mixedProperties?.includes(key) ?? false;
    }

    function effectiveFormat(shape, format) {
        return {
            bold: format?.bold ?? Boolean(shape.bold),
            italic: format?.italic ?? false,
            fontSize: format?.fontSize ?? shape.fontSize,
            color: (format?.color ?? shape.color ?? defaultColor).toUpperCase(),
            align: format?.align ?? 'left',
        };
    }

    function prepareParagraphs(slide) {
        for (const shape of slide.shapes) {
            for (const paragraph of shape.paragraphs) {
                paragraph.saved = paragraph.text;
                paragraph.savedFormat = effectiveFormat(shape, paragraph.format);
                paragraph.format = { ...paragraph.savedFormat };
                paragraph.forceFormat = new Set();
            }
        }
        return slide;
    }

    function sizeDraft() {
        return document.activeElement === sizeInput && (sizeInput.validity.badInput || sizeInput.value !== displayedSize);
    }

    function showSize() {
        const size = activeParagraph?.format.fontSize;
        const editable = editableSize(size);
        sizeInput.value = editable ? size : '';
        if (size != null && !editable) sizeInput.title = `${size} pt is outside the editable range of 1 to 400 pt.`;
        else sizeInput.removeAttribute('title');
        displayedSize = sizeInput.value;
    }

    function updateFormatControls(resetSize = false) {
        const format = canEdit && !authoring ? activeParagraph?.format : undefined;
        sizeInput.disabled = colorInput.disabled = !format;
        if (resetSize || !sizeDraft()) showSize();
        colorInput.value = format?.color ?? defaultColor;
        colorInput.parentElement.style.setProperty('--text-color', colorInput.value);
        const hint = activeParagraph?.mixed ? 'Mixed formatting' : '';
        if (mixedHint.textContent !== hint) mixedHint.textContent = hint;
        for (const button of [...marks, ...alignments]) {
            button.disabled = !format;
            button.setAttribute('aria-pressed', button.dataset.align ? format?.align === button.dataset.align :
                Boolean(format?.[button.id]));
        }
    }

    function selectParagraph(paragraph) {
        if (paragraph === activeParagraph) return;
        fields.get(activeParagraph)?.parentElement.removeAttribute('data-active');
        activeParagraph = paragraph;
        fields.get(paragraph)?.parentElement.setAttribute('data-active', '');
        updateFormatControls(true);
    }

    function updateParagraphStyle(paragraph) {
        const field = fields.get(paragraph);
        if (field) layoutText(field.parentElement, paragraph);
        const preview = previews.get(paragraph);
        if (preview) layoutText(preview, paragraph);
    }

    function setFormat(paragraph, key, value, force) {
        paragraph.format[key] = value;
        if (force && isMixedProperty(paragraph, key)) paragraph.forceFormat.add(key);
        else paragraph.forceFormat.delete(key);
        trackChange(paragraph);
        updateParagraphStyle(paragraph);
        if (paragraph === activeParagraph) updateFormatControls();
    }

    function applyFormat(key, after, restoreFocus = true) {
        const paragraph = activeParagraph;
        if (!canEdit || presenting || authoring || !paragraph) return;
        const before = paragraph.format[key];
        const wasForced = paragraph.forceFormat.has(key);
        const force = isMixedProperty(paragraph, key);
        if (before !== after || force && !wasForced) {
            typing = null;
            record({ slide: index, paragraph, key, before, after, wasForced, force });
            setFormat(paragraph, key, after, force);
            notifyChange();
        }
        if (restoreFocus) fields.get(paragraph).focus({ preventScroll: true });
    }

    function record(action) {
        future.length = 0;
        history.push(action);
        if (history.length > 200) history.shift();
    }

    function edit(event, paragraph) {
        const field = event.target;
        if (authoring) {
            field.value = paragraph.text;
            return;
        }
        const text = field.value.replace(/[\r\n]+/g, ' ');
        if (text !== field.value) {
            const caret = field.selectionStart;
            field.value = text;
            field.setSelectionRange(caret, caret);
        }
        if (text === paragraph.text) return;

        const previous = history.at(-1);
        if (!typing || previous?.paragraph !== paragraph || typing.type !== event.inputType ||
            event.timeStamp - typing.time > 800 || typing.end !== field.selectionStart - (event.data?.length ?? 0)) {
            record({ slide: index, paragraph, before: paragraph.text, after: text });
        } else {
            previous.after = text;
        }
        typing = { type: event.inputType, time: event.timeStamp, end: field.selectionStart };
        setText(paragraph, text);
        notifyChange();
    }

    function moveHistory(redo) {
        if (byId(redo ? 'redo' : 'undo').disabled) return;
        typing = null;
        const action = (redo ? future : history).pop();
        (redo ? history : future).push(action);
        if (action.append) {
            if (redo) addSlide(action.append);
            else {
                deck.slides.pop();
                const button = rail.lastElementChild;
                thumbnailObserver?.unobserve(button);
                clearThumbnailPreview(thumbnails.get(button));
                thumbnails.delete(button);
                button.remove();
                selectSlide(action.previous);
            }
        } else {
            if (index !== action.slide) selectSlide(action.slide);
            const field = fields.get(action.paragraph);
            const value = redo ? action.after : action.before;
            if (action.key) {
                setFormat(action.paragraph, action.key, value, redo ? action.force : action.wasForced);
            } else {
                field.value = value;
                setText(action.paragraph, value);
            }
            field.focus({ preventScroll: true });
        }
        notifyChange();
    }

    function blankSlide() {
        const { width, height } = deck;
        const shape = (id, y, h, fontSize) => ({
            id, role: id, x: width * .075, y: height * y, width: width * .85, height: height * h,
            fontSize, bold: id === -1, paragraphs: [{ text: '', readOnly: false }],
        });
        return prepareParagraphs({
            shapes: [shape(-1, .1, .18, 40), shape(-2, .31, .55, 24)], hasUnsupportedContent: false,
            sectionName: deck.slides.at(-1)?.sectionName,
        });
    }

    function addSlide(slide) {
        deck.slides.push(slide);
        addThumbnail(slide, deck.slides.length - 1);
        selectSlide(deck.slides.length - 1);
        canvas.querySelector('textarea')?.focus();
    }

    function append() {
        if (byId('new-slide').disabled) return;
        const slide = blankSlide();
        record({ slide: deck.slides.length, append: slide, previous: index });
        addSlide(slide);
        notifyChange();
    }

    function editor(paragraph, label) {
        const wrapper = document.createElement('div');
        wrapper.className = 'paragraph';
        wrapper.dataset.text = paragraph.text;
        const field = document.createElement('textarea');
        field.rows = 1;
        field.readOnly = Boolean(authoring);
        field.maxLength = 32767;
        field.value = paragraph.text;
        field.placeholder = label === 'Title' ? 'Click to add title' : 'Click to add text';
        field.setAttribute('aria-label', label);
        field.addEventListener('input', event => edit(event, paragraph));
        field.addEventListener('focus', () => selectParagraph(paragraph));
        field.addEventListener('click', () => { if (!authoring) selectParagraph(paragraph); });
        field.addEventListener('blur', () => { typing = null; });
        field.addEventListener('compositionstart', () => { composingField = field; });
        field.addEventListener('compositionend', () => { if (composingField === field) composingField = null; });
        field.addEventListener('beforeinput', event => {
            if (event.inputType === 'historyUndo' || event.inputType === 'historyRedo') {
                event.preventDefault();
                moveHistory(event.inputType === 'historyRedo');
            }
        });
        fields.set(paragraph, field);
        wrapper.append(field);
        layoutText(wrapper, paragraph);
        return wrapper;
    }

    function layout(element, shape) {
        const percent = value => String(100 * value) + '%';
        const matrix = shape.groupMatrix;
        Object.assign(element.style, {
            left: percent(shape.x / deck.width), top: percent(shape.y / deck.height),
            width: percent(shape.width / deck.width), height: percent(shape.height / deck.height),
            transformOrigin: matrix ? '0 0' : '',
            transform: matrix ? `matrix(${matrix.a}, ${matrix.b}, ${matrix.c}, ${matrix.d}, 0, 0)` :
                shape.drawing ? `rotate(${shape.drawing.rotation}deg) scale(${shape.drawing.flipHorizontal ? -1 : 1}, ${shape.drawing.flipVertical ? -1 : 1})` : '',
        });
    }

    function slidePoints(value) {
        return String(100 * value / deck.width) + 'cqw';
    }

    function layoutText(element, { format, typeface }) {
        Object.assign(element.style, {
            fontSize: slidePoints(format.fontSize),
            fontFamily: typeface ? CSS.escape(typeface) + ', Calibri, Carlito, "Segoe UI", sans-serif' : '',
            fontWeight: format.bold ? '700' : '400', fontStyle: format.italic ? 'italic' : 'normal',
            color: format.color,
            textAlign: justifiedAlignments.includes(format.align) ? 'justify' : format.align,
            textAlignLast: distributedAlignments.includes(format.align) ? 'justify' : '',
        });
    }

    function svgElement(tag, attributes) {
        const element = document.createElementNS(svgNamespace, tag);
        for (const [name, value] of Object.entries(attributes)) element.setAttribute(name, value);
        return element;
    }

    function renderPicture(drawing) {
        const source = deck.images?.[drawing.image];
        if (typeof source !== 'string' || !/^data:image\/(png|jpeg|gif|webp|bmp);base64,/.test(source)) return;
        const frame = document.createElement('div');
        frame.className = 'shape-picture';
        const image = document.createElement('img');
        image.alt = '';
        image.draggable = false;
        image.setAttribute('decoding', 'async');
        image.src = source;
        if (drawing.crop) {
            const { left, top, right, bottom } = drawing.crop;
            const width = 1 - left - right, height = 1 - top - bottom;
            Object.assign(image.style, {
                left: `${-left / width * 100}%`, top: `${-top / height * 100}%`,
                width: `${100 / width}%`, height: `${100 / height}%`,
            });
        }
        frame.append(image);
        return frame;
    }

    function lineMarker(svg, path, side, type, color) {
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

    function backgroundGradient(gradient) {
        if (!gradient) return '';
        const [x, y] = gradientDirection(gradient, deck.width, deck.height);
        const angle = 90 + Math.atan2(y, x) * 180 / Math.PI;
        const stops = gradient.stops.map(({ offset, color }) => `${color} ${offset * 100}%`);
        return `linear-gradient(${angle}deg in srgb, ${stops.join(', ')})`;
    }

    function renderDrawing(shape) {
        const drawing = shape.drawing;
        if (!drawing) return;
        if (drawing.image != null) return renderPicture(drawing);
        if (!drawing.fill && !drawing.gradient && !drawing.stroke) return;
        if (drawing.geometry === 'custom' && !drawing.paths?.length) return;
        const width = shape.width || 1, height = shape.height || 1;
        const svg = svgElement('svg', { class: 'shape-drawing', viewBox: `0 0 ${width} ${height}`, 'aria-hidden': 'true' });
        svg.style.width = slidePoints(width);
        svg.style.height = slidePoints(height);
        const fill = drawing.gradient ? gradientFill(svg, drawing.gradient, width, height) : drawing.fill ?? 'none';
        const dash = drawing.customDash ?? (Object.hasOwn(dashes, drawing.dash) ? dashes[drawing.dash] : null);
        const dashArray = dash?.map(length => length * drawing.strokeWidth).join(' ');
        const connector = drawing.geometry === 'line' || /^(bent|curved)Connector[2-5]$/.test(drawing.geometry);
        if (drawing.paths?.length) {
            for (const path of drawing.paths) {
                paint(svgElement('path', { d: path.data }), path.fill, path.stroke);
            }
        } else {
            paint(presetGeometry(shape, width, height), true, true);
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

    function presetGeometry(shape, width, height) {
        const { geometry } = shape.drawing;
        if (geometry === 'line') {
            return svgElement('line', { x1: 0, y1: 0, x2: shape.width, y2: shape.height });
        }
        if (geometry === 'ellipse') {
            return svgElement('ellipse', { cx: width / 2, cy: height / 2, rx: width / 2, ry: height / 2 });
        }
        if (Object.hasOwn(polygons, geometry)) {
            const points = polygons[geometry].map(([x, y]) => `${x * width},${y * height}`).join(' ');
            return svgElement('polygon', { points });
        }
        const radius = geometry === 'roundRect' ? Math.min(width, height) * .16667 : 0;
        return svgElement('rect', { width, height, rx: radius });
    }

    function renderTable(shape, interactive) {
        const table = document.createElement('table');
        table.className = 'shape-table';
        table.setAttribute('aria-label', 'Slide table');
        table.style.fontSize = slidePoints(shape.fontSize);
        const columns = document.createElement('colgroup');
        const totalWidth = shape.table.columns.reduce((total, width) => total + width, 0);
        const totalHeight = shape.table.rows.reduce((total, row) => total + row.height, 0);
        for (const width of shape.table.columns) {
            const column = document.createElement('col');
            column.style.width = (width / totalWidth * 100) + '%';
            columns.append(column);
        }
        table.append(columns);
        const body = table.createTBody();
        for (const [row, data] of shape.table.rows.entries()) {
            const tr = body.insertRow();
            tr.style.height = (data.height / totalHeight * 100) + '%';
            for (const cell of data.cells) {
                const td = tr.insertCell();
                td.colSpan = cell.colSpan;
                td.rowSpan = cell.rowSpan;
                td.style.backgroundColor = cell.fill ?? '';
                if (cell.borderColors) {
                    for (const [index, side] of ['Left', 'Right', 'Top', 'Bottom'].entries()) {
                        td.style[`border${side}Color`] = cell.borderColors[index] ?? '';
                    }
                } else {
                    td.style.borderColor = cell.border ?? '';
                }
                const text = document.createElement('div');
                text.style.color = cell.textColor ?? '';
                if (cell.bold) text.style.fontWeight = '700';
                let offset = 0;
                for (const run of cell.textRuns ?? []) {
                    text.append(cell.text.slice(offset, run.start));
                    const span = document.createElement('span');
                    offset = run.start + run.length;
                    span.textContent = cell.text.slice(run.start, offset);
                    span.style.color = run.color ?? '';
                    if (run.bold != null) span.style.fontWeight = run.bold ? '700' : '400';
                    text.append(span);
                }
                text.append(cell.text.slice(offset));
                td.append(text);
                if (!interactive) continue;
                td.tabIndex = -1;
                td.dataset.row = row;
                td.dataset.column = cell.column;
                td.setAttribute('aria-label', `Row ${row + 1}, column ${cell.column + 1}${cell.text ? ', ' + cell.text : ''}`);
                td.addEventListener('click', event => {
                    if (authoring) return;
                    selectObject(shape);
                    selectCell(row, cell.column, event.shiftKey);
                    td.focus({ preventScroll: true });
                });
                td.addEventListener('dblclick', openCellEditor);
            }
        }
        return table;
    }

    function attachObject(box, shape, duplicateIds, number) {
        if (shape.id <= 0 || shape.table?.canEdit === false || duplicateIds.has(shape.id) ||
            shape.groupPath && !shape.table?.canEdit && !shape.groupTransform?.canMove && !shape.groupTransform?.canResize) return;
        const label = shape.table ? 'Table' : shape.drawing?.image != null ? 'Picture' : 'Shape';
        box.classList.add('selectable');
        box.tabIndex = 0;
        box.setAttribute('aria-label', `${label} ${number + 1}`);
        objects.set(shape, box);
        box.addEventListener('focusin', event => {
            if (authoring || event.target.closest('td')) return;
            selectObject(shape);
            if (event.target === box) selectParagraph(undefined);
        });
        box.addEventListener('pointerdown', event => {
            if (event.target.closest('textarea, td')) return;
            startGesture(event, shape);
        });
        box.addEventListener('click', event => {
            if (authoring || event.target.closest('td')) return;
            selectObject(shape);
            if (!event.target.closest('textarea')) box.focus({ preventScroll: true });
        });
    }

    function render(target, slide, miniature) {
        target.replaceChildren();
        target.style.backgroundColor = slide.background ?? '';
        target.style.backgroundImage = backgroundGradient(slide.backgroundGradient);
        const editing = !miniature && !presenting && canEdit;
        const duplicateIds = new Set();
        if (editing) {
            const ids = new Set();
            for (const { id } of slide.shapes) {
                if (ids.has(id)) duplicateIds.add(id);
                ids.add(id);
            }
        }
        slide.shapes.forEach((shape, number) => {
            const box = document.createElement('div');
            box.className = 'shape';
            if (shape.groupMatrix) box.classList.add('grouped');
            layout(box, shape);
            if (editing) attachObject(box, shape, duplicateIds, number);
            if (shape.table) {
                box.append(renderTable(shape, editing && objects.has(shape) && shape.table.canEdit));
                target.append(box);
                return;
            }
            const drawing = renderDrawing(shape);
            if (drawing) box.append(drawing);
            if (!shape.paragraphs.length) {
                box.classList.add('decoration');
                target.append(box);
                return;
            }
            const text = document.createElement('div');
            text.className = 'shape-text';
            const textBox = shape.textBox;
            if (textBox) {
                text.style.inset = [textBox.top, textBox.right, textBox.bottom, textBox.left].map(slidePoints).join(' ');
                if (textBox.anchor === 'ctr') text.style.justifyContent = 'safe center';
                if (textBox.anchor === 'b') text.style.justifyContent = 'safe end';
            }
            box.append(text);
            shape.paragraphs.forEach((paragraph, p) => {
                if (editing && !paragraph.readOnly) {
                    const label = shape.id === -1 ? 'Title' : shape.id === -2 ? 'Body' :
                        `Text box ${number + 1}, paragraph ${p + 1}`;
                    text.append(editor(paragraph, label));
                    box.classList.add('editable');
                } else {
                    const line = document.createElement('p');
                    line.textContent = paragraph.text;
                    layoutText(line, paragraph);
                    if (miniature) previews.set(paragraph, line);
                    if (editing) line.title = 'Read-only paragraph';
                    text.append(line);
                }
                if (!miniature && !presenting) findLines.set(paragraph, text.lastElementChild);
            });
            if (box.classList.contains('editable')) box.addEventListener(objects.has(shape) ? 'dblclick' : 'click', event => {
                if (!authoring && (event.target === box || event.target === text)) box.querySelector('textarea').focus();
            });
            target.append(box);
        });
    }

    function addThumbnail(slide, number) {
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'thumbnail';
        button.setAttribute('aria-label', 'Slide ' + (number + 1));
        button.textContent = number + 1;
        const preview = document.createElement('span');
        preview.className = 'slide';
        preview.setAttribute('aria-hidden', 'true');
        button.append(preview);
        updateThumbnailSection(button, slide.sectionName);
        button.addEventListener('click', () => { if (!authoring) selectSlide(number); });
        rail.append(button);
        thumbnails.set(button, { slide, preview, visible: false, rendered: false });
        if (!thumbnailObserver) updateThumbnail(button);
        else if (!pageAway) thumbnailObserver.observe(button);
    }

    function updateThumbnailSection(button, name) {
        let label = button.querySelector('.thumbnail-section');
        if (!name) {
            label?.remove();
            button.removeAttribute('aria-description');
            return;
        }
        if (!label) {
            label = document.createElement('span');
            label.className = 'thumbnail-section';
            button.append(label);
        }
        label.textContent = label.title = name;
        button.setAttribute('aria-description', 'Section: ' + name);
    }

    function updateThumbnail(button) {
        const thumbnail = thumbnails.get(button);
        if (!thumbnail) return;
        const { slide, preview, visible, rendered } = thumbnail;
        const show = !thumbnailObserver || visible || button.hasAttribute('aria-current');
        if (show === rendered) return;

        if (show) render(preview, slide, true);
        else clearThumbnailPreview(thumbnail);
        thumbnail.rendered = show;
    }

    function clearThumbnailPreview({ slide, preview }) {
        preview.replaceChildren();
        preview.style.backgroundColor = '';
        preview.style.backgroundImage = '';
        for (const shape of slide.shapes) {
            for (const paragraph of shape.paragraphs) previews.delete(paragraph);
        }
    }

    function observeThumbnailVisibility(entries) {
        if (pageAway) return;
        for (const { target, isIntersecting } of entries) {
            const thumbnail = thumbnails.get(target);
            if (!thumbnail) continue;
            thumbnail.visible = isIntersecting;
            updateThumbnail(target);
        }
    }

    function clearThumbnails() {
        thumbnailObserver?.disconnect();
        thumbnails.clear();
        rail.replaceChildren();
    }

    function selectSlide(number, reveal = true) {
        cancelGesture();
        selectObject(undefined);
        objects.clear();
        const count = deck.slides.length;
        index = Math.max(0, Math.min(number, count - 1));
        const slide = deck.slides[index];
        const previous = rail.querySelector('[aria-current]');
        const selected = rail.children[index];
        if (previous !== selected) previous?.removeAttribute('aria-current');
        selected?.setAttribute('aria-current', 'true');
        if (previous !== selected) updateThumbnail(previous);
        updateThumbnail(selected);
        if (reveal && !presenting && selected) {
            if (rail.contains(document.activeElement)) selected.focus({ preventScroll: true });
            selected.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
        }
        byId('position').value = count ? `Slide ${index + 1} of ${count}` : 'No slides';
        byId('zoom').disabled = !count;
        byId('unsupported').hidden = !slide?.hasUnsupportedContent &&
            !(canEdit && slide?.shapes.some(shape => shape.paragraphs.some(p => p.readOnly) || shape.table?.canEdit === false));
        byId('empty').hidden = !!count;
        canvas.hidden = !count;
        canvas.setAttribute('aria-label', 'Slide ' + (index + 1));
        selectParagraph(undefined);
        fields.clear();
        findLines.clear();
        typing = null;
        if (slide) render(canvas, slide, false);
        else canvas.replaceChildren();
        updateAuthoringControls();
        if (!findBar.hidden) showFindMatch();
    }

    function mayAuthor() {
        return canEdit && !presenting && !authoring && !choosingImage && !failure?.conflict && !session.recoveryMessage;
    }

    function updateAuthoringControls() {
        const count = deck?.slides.length ?? 0;
        const enabled = mayAuthor();
        const slideManagementEnabled = enabled && !deck?.slideManagementReadOnly;
        byId('new-slide').disabled = !slideManagementEnabled || count >= 256;
        byId('previous').disabled = Boolean(authoring) || index === 0;
        byId('next').disabled = Boolean(authoring) || index + 1 >= count;
        byId('present').disabled = !count || Boolean(authoring);
        findButton.disabled = !deck || Boolean(authoring);
        findText.readOnly = Boolean(authoring);
        slideActions.disabled = !slideManagementEnabled || !count;
        for (const [value, disabled] of Object.entries({
            slideInsert: count >= 256, slideDuplicate: count >= 256, earlier: index === 0,
            later: index + 1 >= count, slideDelete: count <= 1,
        })) slideActions.querySelector(`option[value="${value}"]`).disabled = disabled;
        for (const id of ['insert-shape', 'insert-image', 'insert-table']) {
            byId(id).disabled = !enabled || !count;
        }
        objectActions.disabled = !enabled || !selectedShape || Boolean(selectedShape.groupPath);
        objectFrame?.querySelectorAll('button').forEach(button => { button.disabled = !enabled; });
        updateTableControls();
    }

    const directions = {
        nw: 'top left', n: 'top', ne: 'top right', e: 'right',
        se: 'bottom right', s: 'bottom', sw: 'bottom left', w: 'left',
    };

    function canTransform(shape, edge) {
        return edge === 'move' ? !shape.groupPath || shape.groupTransform?.canMove :
            !shape.table && shape.width > 0 && shape.height > 0 && (!shape.groupPath || shape.groupTransform?.canResize);
    }

    function selectObject(shape) {
        if (shape === selectedShape) return;
        objects.get(selectedShape)?.removeAttribute('data-selected');
        objectFrame?.remove();
        objectFrame = undefined;
        selectedShape = shape;
        activeCell = cellAnchor = undefined;
        if (shape) {
            objects.get(shape).dataset.selected = '';
            objectFrame = document.createElement('div');
            objectFrame.className = 'object-frame';
            layoutFrame(shape);
            if (canTransform(shape, 'move')) addHandle('move', 'Move selected object');
            if (canTransform(shape, 'e')) {
                for (const [edge, name] of Object.entries(directions)) addHandle(edge, 'Resize ' + name);
            }
            canvas.append(objectFrame);
            if (shape.table?.canEdit) {
                const firstRow = shape.table.rows.findIndex(row => row.cells.length > 0);
                const firstCell = shape.table.rows[firstRow]?.cells[0];
                if (firstCell) activeCell = cellAnchor = cellAt(firstRow, firstCell.column);
            }
        }
        updateAuthoringControls();

        function addHandle(edge, label) {
            const button = document.createElement('button');
            button.type = 'button';
            button.className = 'object-handle';
            button.dataset.handle = edge;
            button.setAttribute('aria-label', label);
            button.title = label + ' with the pointer or arrow keys';
            if (edge === 'move') {
                const icon = svgElement('svg', { viewBox: '0 0 24 24', 'aria-hidden': 'true' });
                icon.append(svgElement('path', {
                    d: 'M12 2v20M2 12h20m-16-4-4 4 4 4m12-8 4 4-4 4M8 6l4-4 4 4m-8 12 4 4 4-4',
                }));
                button.append(icon);
            }
            button.addEventListener('pointerdown', event => startGesture(event, shape, edge));
            objectFrame.append(button);
        }
    }

    function layoutFrame(shape) {
        layout(objectFrame, shape);
        if (!shape.groupMatrix)
            objectFrame.style.transform = shape.drawing?.rotation ? `rotate(${shape.drawing.rotation}deg)` : '';
        objectFrame.style.setProperty('--object-top', slidePoints(shape.y));
    }

    function startGesture(event, shape, edge = 'move') {
        if (event.button !== 0 || !mayAuthor() || composingField || gesture || !canTransform(shape, edge)) return;
        const { width, height } = canvas.getBoundingClientRect();
        if (!width || !height) return;
        event.preventDefault();
        selectObject(shape);
        selectParagraph(undefined);
        (event.currentTarget.dataset.handle ? event.currentTarget : objects.get(shape)).focus({ preventScroll: true });
        gesture = { shape, edge, pointer: event.pointerId, x: event.clientX, y: event.clientY,
            scaleX: deck.width / width, scaleY: deck.height / height };
        canvas.setPointerCapture?.(event.pointerId);
    }

    function transformBounds(shape, edge, dx, dy) {
        if (edge === 'move') return { x: shape.x + dx, y: shape.y + dy };
        const horizontal = edge.includes('w') ? -1 : Number(edge.includes('e'));
        const vertical = edge.includes('n') ? -1 : Number(edge.includes('s'));
        if (shape.groupMatrix) {
            const { a, b, c, d } = shape.groupMatrix;
            const determinant = a * d - b * c;
            const localX = (d * dx - c * dy) / determinant;
            const localY = (a * dy - b * dx) / determinant;
            const width = Math.max(Math.min(8, shape.width), shape.width + horizontal * localX);
            const height = Math.max(Math.min(8, shape.height), shape.height + vertical * localY);
            const left = horizontal < 0 ? shape.width - width : 0;
            const top = vertical < 0 ? shape.height - height : 0;
            return { width, height, x: shape.x + a * left + c * top, y: shape.y + b * left + d * top };
        }
        const angle = (shape.drawing?.rotation ?? 0) * Math.PI / 180;
        const cos = Math.cos(angle), sin = Math.sin(angle);
        const width = Math.max(Math.min(8, shape.width), shape.width + horizontal * (dx * cos + dy * sin));
        const height = Math.max(Math.min(8, shape.height), shape.height + vertical * (-dx * sin + dy * cos));
        const centerX = horizontal * (width - shape.width) / 2;
        const centerY = vertical * (height - shape.height) / 2;
        return { width, height, x: shape.x + centerX * cos - centerY * sin + (shape.width - width) / 2,
            y: shape.y + centerX * sin + centerY * cos + (shape.height - height) / 2 };
    }

    function previewBounds(shape, bounds) {
        const box = objects.get(shape);
        const preview = { ...shape, ...bounds };
        layout(box, preview);
        const drawing = box.querySelector('.shape-drawing');
        if (drawing) {
            drawing.style.width = slidePoints(preview.width || 1);
            drawing.style.height = slidePoints(preview.height || 1);
            if (bounds?.width != null) drawing.setAttribute('preserveAspectRatio', 'none');
            else drawing.removeAttribute('preserveAspectRatio');
        }
        layoutFrame(preview);
    }

    function moveGesture(event) {
        if (event.pointerId !== gesture?.pointer) return;
        const dx = event.clientX - gesture.x, dy = event.clientY - gesture.y;
        if (!gesture.bounds && Math.hypot(dx, dy) < 3) return;
        gesture.bounds = transformBounds(gesture.shape, gesture.edge, dx * gesture.scaleX, dy * gesture.scaleY);
        canvas.classList.add('transforming');
        previewBounds(gesture.shape, gesture.bounds);
    }

    function cancelGesture() {
        if (!gesture) return;
        const { shape, pointer } = gesture;
        gesture = undefined;
        if (canvas.hasPointerCapture?.(pointer)) canvas.releasePointerCapture(pointer);
        canvas.classList.remove('transforming');
        previewBounds(shape);
    }

    function finishGesture(event) {
        if (event.pointerId !== gesture?.pointer) return;
        if (event.type === 'pointerup') moveGesture(event);
        const { shape, bounds } = gesture;
        cancelGesture();
        if (event.type === 'pointerup' && bounds) transformObject(shape, bounds);
    }

    function transformObject(shape, bounds) {
        const changes = Object.fromEntries(Object.entries(bounds).filter(([key, value]) => Math.abs(shape[key] - value) >= .00008));
        if (Object.keys(changes).length) void runEdit({ kind: 'transform', shape: shape.id, ...changes });
    }

    function cellAt(row, column) {
        const table = selectedShape?.table;
        if (!table || !table.rows[row] || column < 0 || column >= table.columns.length) return;
        for (let r = row; r >= 0; r--) {
            const cell = table.rows[r].cells.find(cell => r + cell.rowSpan > row &&
                cell.column <= column && cell.column + cell.colSpan > column);
            if (cell) return { ...cell, row: r };
        }
    }

    function selectCell(row, column, extend = false) {
        const cell = cellAt(row, column);
        if (!cell) return;
        activeCell = cell;
        if (!extend || !cellAnchor) cellAnchor = cell;
        updateTableControls();
    }

    function rangeForCells() {
        if (!activeCell || !cellAnchor) return;
        const row = Math.min(activeCell.row, cellAnchor.row);
        const column = Math.min(activeCell.column, cellAnchor.column);
        const endRow = Math.max(activeCell.row + activeCell.rowSpan, cellAnchor.row + cellAnchor.rowSpan);
        const endColumn = Math.max(activeCell.column + activeCell.colSpan, cellAnchor.column + cellAnchor.colSpan);
        return { row, column, rows: endRow - row, columns: endColumn - column };
    }

    function updateTableControls() {
        const cells = objects.get(selectedShape)?.querySelectorAll('td[data-row]');
        const range = rangeForCells();
        const editable = Boolean(selectedShape?.table?.canEdit && range && !presenting);
        tableTools.hidden = !editable;
        if (!editable) return;
        const { row, column, rows, columns } = range;
        const { row: activeRow, column: activeColumn, rowSpan, colSpan, fill, border } = activeCell;
        const table = selectedShape.table;
        const multiple = activeCell.row !== cellAnchor.row || activeCell.column !== cellAnchor.column;
        byId('table-position').textContent = multiple
            ? `Rows ${row + 1} to ${row + rows}, columns ${column + 1} to ${column + columns}`
            : `Row ${row + 1}, column ${column + 1}`;
        let containsMerge = false;
        for (const td of cells) {
            const r = Number(td.dataset.row), c = Number(td.dataset.column);
            const included = r < row + rows && r + td.rowSpan > row && c < column + columns && c + td.colSpan > column;
            td.toggleAttribute('data-cell-selected', included);
            containsMerge ||= included && (td.rowSpan > 1 || td.colSpan > 1);
        }
        byId('table-height').value = table.rows[activeRow].height;
        byId('table-width').value = table.columns[activeColumn];
        byId('table-fill').value = colorHex.test(fill) ? fill : '#ffffff';
        byId('table-border').value = colorHex.test(border) ? border : '#cbd5e1';
        for (const input of tableTools.querySelectorAll('input, button, select')) input.disabled = !mayAuthor();
        for (const kind of ['rowBefore', 'rowAfter']) {
            tableActions.querySelector(`[value="${kind}"]`).disabled =
                table.rows.length >= 100 || (table.rows.length + 1) * table.columns.length > 2500;
        }
        for (const kind of ['columnBefore', 'columnAfter']) {
            tableActions.querySelector(`[value="${kind}"]`).disabled =
                table.columns.length >= 100 || table.rows.length * (table.columns.length + 1) > 2500;
        }
        tableActions.querySelector('[value="tableDeleteRow"]').disabled = table.rows.length <= 1;
        tableActions.querySelector('[value="tableDeleteColumn"]').disabled = table.columns.length <= 1;
        tableActions.querySelector('[value="tableMerge"]').disabled = !multiple || containsMerge;
        tableActions.querySelector('[value="tableSplit"]').disabled = rowSpan === 1 && colSpan === 1;
    }

    function validTableCellStyle(cell) {
        const validPaint = value => value == null || typeof value === 'string' && tablePaintHex.test(value);
        const validBold = value => value == null || typeof value === 'boolean';
        if (![cell.fill, cell.border, cell.textColor].every(validPaint) || !validBold(cell.bold) ||
            cell.borderColors != null && (!Array.isArray(cell.borderColors) || cell.borderColors.length !== 4 ||
                !cell.borderColors.every(validPaint))) return false;
        if (cell.textRuns == null) return true;
        let end = 0;
        return Array.isArray(cell.textRuns) && cell.textRuns.every(run => {
            if (!Number.isInteger(run?.start) || run.start < end || !Number.isInteger(run.length) ||
                run.length < 1 || run.start + run.length > cell.text.length || !validPaint(run.color) ||
                !validBold(run.bold)) return false;
            end = run.start + run.length;
            return true;
        });
    }

    function validTable(table) {
        return table == null || typeof table.canEdit === 'boolean' &&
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

    function validFormat(format) {
        return format == null || typeof format === 'object' && !Array.isArray(format) &&
            (format.bold == null || typeof format.bold === 'boolean') &&
            (format.italic == null || typeof format.italic === 'boolean') &&
            (format.fontSize == null || Number.isFinite(format.fontSize) && format.fontSize > 0) &&
            (format.color == null || typeof format.color === 'string' && /^#[0-9a-f]{6}$/i.test(format.color)) &&
            (format.align == null || supportedAlignments.includes(format.align));
    }

    async function request(options, previousImages) {
        const response = await fetch(document.body.dataset.apiUrl, {
            cache: 'no-store', credentials: 'same-origin', headers: { Accept: 'application/json' }, ...options,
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
                (slide.sectionName == null || typeof slide.sectionName === 'string'))
            || (data.presenceScope != null && typeof data.presenceScope !== 'string')
            || (data.canWrite !== undefined && typeof data.canWrite !== 'boolean')
            || typeof data.csrfToken !== 'string' || typeof data.version !== 'string' || typeof data.canEdit !== 'boolean') {
            throw Object.assign(new Error(data?.error || 'The server did not return a presentation.'), { status: response.status });
        }
        return data;
    }

    function useRevision(data) {
        version = data.version;
        csrfToken = data.csrfToken;
        revisionImages = typeof data.imageDigest === 'string' && /^[A-Fa-f0-9]{64}$/.test(data.imageDigest) &&
            Array.isArray(data.deck.images) && data.deck.images.length
            ? { digest: data.imageDigest, urls: data.deck.images } : undefined;
        mergeScope = data.mergeScope;
        presenceScope = data.presenceScope;
        canWrite = data.canWrite;
        canEdit = data.canEdit && !data.deck.readOnly;
        savedCount = data.deck.slides.length;
        if (deck !== data.deck) {
            deck.slideManagementReadOnly = data.deck.slideManagementReadOnly;
            data.deck.slides.forEach(({ sectionName }, i) => {
                const slide = deck.slides[i];
                if (slide.sectionName === sectionName) return;
                slide.sectionName = sectionName;
                updateThumbnailSection(rail.children[i], sectionName);
            });
        }
        byId('document-name').textContent = byId('document-name').title = data.name;
        document.title = data.name + ' · CellBridge';
    }

    function showError(message, retry) {
        byId('message').textContent = message;
        byId('retry').hidden = !retry;
        byId('notice').hidden = false;
    }

    function busy() {
        if (savingCount || authoring || gesture || choosingImage || [shapeDialog, tableDialog, cellDialog].some(dialog => dialog.open) ||
            failure?.conflict || session.recoveryMessage || composingField) return true;
        if (sizeDraft()) return true;
        for (const [paragraph, field] of fields) {
            // Textareas normalize carriage returns to line feeds.
            if (field.value !== paragraph.text.replace(/\r\n?/g, '\n')) return true;
        }
        return false;
    }

    function refreshedIndex(previousSlide, previousIndex, slides) {
        const slideId = previousSlide?.slideId;
        return slideId == null ? previousIndex : slides.findIndex(slide => slide.slideId === slideId);
    }

    function refreshedShape(previousSlide, nextSlide, shape) {
        if (!nextSlide) return;
        if (shape.id > 0) return nextSlide.shapes.find(next => next.id === shape.id && sameGroupPath(shape, next));
        if (shape.role == null || previousSlide.slideId == null || nextSlide.slideId !== previousSlide.slideId) return;

        const matches = nextSlide.shapes.filter(next => next.role === shape.role);
        if (matches.length === 1) return matches[0];
    }

    function install(data, edit) {
        const previousIndex = index;
        const previousSlides = deck?.slides;
        const previousSlide = previousSlides?.[previousIndex];
        const active = document.activeElement;
        const previousObject = selectedShape;
        const previousCell = activeCell;
        const handle = objectFrame?.contains(active) ? active.dataset.handle : undefined;
        const objectFocused = objects.get(previousObject) === active || Boolean(active.closest('td[data-row]'));
        const thumbnail = [...rail.children].indexOf(active);
        const previousField = fields.get(activeParagraph);
        const shape = previousField && previousSlide?.shapes.find(shape => shape.paragraphs.includes(activeParagraph));
        const scroll = [rail, stage].map(element => [element, element.scrollLeft, element.scrollTop]);
        const paragraphIndex = shape?.paragraphs.indexOf(activeParagraph);
        const selection = shape && [previousField.selectionStart, previousField.selectionEnd, previousField.selectionDirection];
        const fieldScroll = shape && { scrollLeft: previousField.scrollLeft, scrollTop: previousField.scrollTop };
        const box = shape && previousField.closest('.shape-text');
        const boxScroll = box && { scrollLeft: box.scrollLeft, scrollTop: box.scrollTop };

        deck = data.deck;
        useRevision(data);
        changed.clear();
        if (!edit) history.length = future.length = 0;
        failure = null;
        autosaved = false;
        document.body.style.setProperty('--ratio', deck.width / deck.height);
        clearThumbnails();
        deck.slides.forEach((slide, i) => addThumbnail(prepareParagraphs(slide), i));
        const nextIndex = refreshedIndex(previousSlide, previousIndex, deck.slides);
        const insertedSlide = edit?.kind === 'slideInsert' || edit?.kind === 'slideDuplicate';
        const target = insertedSlide ? Math.min(previousIndex + 1, deck.slides.length - 1) :
            edit?.kind === 'slideMove' ? edit.target : nextIndex < 0 ? previousIndex : nextIndex;
        selectSlide(target, false);
        if (edit) restoreTextHistory(previousSlides, edit);
        findButton.disabled = false;
        refreshFind();
        updateControls();
        byId('notice').hidden = true;

        if (shape && !insertedSlide) {
            const nextShape = refreshedShape(previousSlide, deck.slides[nextIndex], shape);
            const paragraph = nextShape?.paragraphs[paragraphIndex];
            const field = fields.get(paragraph);
            const focusedTool = formatTools.contains(active);
            if (field) {
                selectParagraph(paragraph);
                if (active === previousField) field.focus({ preventScroll: true });
                else if (focusedTool) active.focus({ preventScroll: true });
                field.setSelectionRange(...selection);
                Object.assign(field, fieldScroll);
                Object.assign(field.closest('.shape-text'), boxScroll);
            } else if (!canvas.hidden && (active === previousField || focusedTool)) canvas.focus({ preventScroll: true });
        }
        const newSlide = deck.slides[index];
        const sameSlide = newSlide && previousSlide && !insertedSlide && edit?.kind !== 'slideDelete' &&
            (index === nextIndex || edit?.kind === 'slideMove');
        if (sameSlide) {
            const object = insertion.includes(edit?.kind)
                ? newSlide.shapes.find(shape => !previousSlide.shapes.some(previous => previous.id === shape.id))
                : previousObject && refreshedShape(previousSlide, newSlide, previousObject);
            if (objects.has(object)) {
                selectObject(object);
                if (previousCell && object.table?.canEdit && !insertion.includes(edit?.kind)) {
                    const row = edit?.kind === 'tableMerge' ? edit.row : previousCell.row;
                    const column = edit?.kind === 'tableMerge' ? edit.column : previousCell.column;
                    selectCell(Math.min(row, object.table.rows.length - 1), Math.min(column, object.table.columns.length - 1));
                }
                if (handle) {
                    // The save keeps controls disabled until the request finishes.
                    if (authoring) authoring.focusHandle = handle;
                    else objectFrame.querySelector(`[data-handle="${handle}"]`)?.focus({ preventScroll: true });
                } else if (objectFocused) {
                    const cell = activeCell && objects.get(object).querySelector(`[data-row="${activeCell.row}"][data-column="${activeCell.column}"]`);
                    (cell || objects.get(object)).focus({ preventScroll: true });
                }
            } else if (objectFocused || handle) canvas.focus({ preventScroll: true });
        }
        if (thumbnail >= 0) {
            const nextThumbnail = refreshedIndex(previousSlides?.[thumbnail], thumbnail, deck.slides);
            (rail.children[nextThumbnail] ?? rail.children[index])?.focus({ preventScroll: true });
        }
        for (const [element, left, top] of scroll) {
            element.scrollLeft = left;
            element.scrollTop = top;
        }
    }

    function restoreTextHistory(previousSlides, edit) {
        for (const stack of [history, future]) {
            for (let i = stack.length - 1; i >= 0; i--) {
                const action = stack[i];
                const previous = previousSlides[action.slide];
                const next = refreshedIndex(previous, action.slide, deck.slides);
                const slide = deck.slides[next];
                const shape = action.paragraph && previous?.shapes.find(shape => shape.paragraphs.includes(action.paragraph));
                const paragraph = shape && refreshedShape(previous, slide, shape)?.paragraphs[shape.paragraphs.indexOf(action.paragraph)];
                if (!paragraph || paragraph.readOnly || paragraph.text !== action.paragraph.text ||
                    formatKeys.some(key => paragraph.format[key] !== action.paragraph.format[key]) ||
                    (previous.slideId == null && edit.kind.startsWith('slide'))) {
                    stack.splice(i, 1);
                } else {
                    action.slide = next;
                    action.paragraph = paragraph;
                }
            }
        }
    }

    async function load() {
        byId('notice').hidden = true;
        setStatus('loading', 'Loading…');
        try {
            install(await request());
            if (presenceScope) session.collaborate({
                snapshot: () => ({ version, presenceScope, csrfToken, canWrite, canEdit }),
                busy,
                load: signal => request({ signal }),
                install,
            });
        } catch (error) {
            deck = null;
            canEdit = false;
            clearThumbnails();
            setStatus('error', 'Open failed');
            showError(error.message, true);
        }
    }

    function pendingChanges() {
        const changes = [];
        deck.slides.forEach(({ shapes }, slide) => {
            if (slide >= savedCount) changes.push({ slide, shape: 0, paragraph: 0, text: '' });
            for (const shape of shapes) {
                shape.paragraphs.forEach((p, paragraph) => {
                    if (!changed.has(p)) return;
                    const change = { slide, shape: shape.id, paragraph, text: p.text };
                    const keys = formatKeys.filter(key => formatChanged(p, key));
                    if (keys.length) change.format = Object.fromEntries(keys.map(key => [key, p.format[key]]));
                    changes.push(change);
                });
            }
        });
        return changes;
    }

    function sameGroupPath(local, remote) {
        return JSON.stringify(local.groupPath ?? null) === JSON.stringify(remote.groupPath ?? null);
    }

    function sameShape(local, remote) {
        return remote && local.id === remote.id && local.x === remote.x && local.y === remote.y &&
            local.width === remote.width && local.height === remote.height && local.role === remote.role &&
            JSON.stringify(local.drawing) === JSON.stringify(remote.drawing) &&
            JSON.stringify(local.groupMatrix) === JSON.stringify(remote.groupMatrix) &&
            sameGroupPath(local, remote) &&
            JSON.stringify(local.textBox) === JSON.stringify(remote.textBox) &&
            JSON.stringify(local.table) === JSON.stringify(remote.table) &&
            local.paragraphs.length === remote.paragraphs.length &&
            local.paragraphs.every((p, i) => p.readOnly === remote.paragraphs[i].readOnly);
    }

    function mergeRemote(fresh, sent) {
        // Appending a slide or materializing a placeholder changes package structure.
        if (sent.some(change => change.shape <= 0) || deck.slides.length !== savedCount ||
            fresh.slides.length !== savedCount || deck.width !== fresh.width || deck.height !== fresh.height) return false;
        const images = deck.images ?? [], remoteImages = fresh.images ?? [];
        if (images.length !== remoteImages.length || images.some((image, i) => image !== remoteImages[i])) return false;

        const address = (slide, shape, paragraph) => `${slide}/${shape}/${paragraph}`;
        const sentTargets = new Set(sent.map(change => address(change.slide, change.shape, change.paragraph)));
        const updates = new Map();
        for (const [slide, local] of deck.slides.entries()) {
            const remote = fresh.slides[slide];
            if (local.hasUnsupportedContent !== remote.hasUnsupportedContent || local.background !== remote.background ||
                JSON.stringify(local.backgroundGradient) !== JSON.stringify(remote.backgroundGradient) ||
                local.shapes.length !== remote.shapes.length ||
                new Set(local.shapes.map(shape => shape.id)).size !== local.shapes.length) return false;
            for (const [shapeIndex, shape] of local.shapes.entries()) {
                const next = remote.shapes[shapeIndex];
                if (!sameShape(shape, next)) return false;

                // Paragraphs have no stable IDs. Equal text can mask a move to a different index.
                const savedTextCounts = new Map();
                for (const { saved } of shape.paragraphs) {
                    savedTextCounts.set(saved, (savedTextCounts.get(saved) ?? 0) + 1);
                }
                let hasLocalTarget = false;
                let hasPossibleMove = false;
                for (const [p, paragraph] of shape.paragraphs.entries()) {
                    // This includes edits made while the first POST or the GET was in flight.
                    const field = fields.get(paragraph);
                    const localTarget = changed.has(paragraph) || sentTargets.has(address(slide, shape.id, p)) ||
                        (field && (field === composingField || field.value !== paragraph.text));
                    if (localTarget) {
                        if (shape.id <= 0 || savedTextCounts.get(paragraph.saved) > 1) return false;
                        hasLocalTarget = true;
                    }
                    const remoteParagraph = next.paragraphs[p];
                    const { text, mixed, formatFingerprint, typeface } = remoteParagraph;
                    const nextFormat = effectiveFormat(next, remoteParagraph.format);
                    if (text === paragraph.saved && Boolean(mixed) === Boolean(paragraph.mixed) &&
                        (formatFingerprint ?? null) === (paragraph.formatFingerprint ?? null) && typeface === paragraph.typeface &&
                        formatKeys.every(key => nextFormat[key] === paragraph.savedFormat[key])) continue;
                    if (localTarget) return false;
                    if (text !== paragraph.saved && savedTextCounts.has(text)) hasPossibleMove = true;
                    updates.set(paragraph, { ...remoteParagraph, format: nextFormat });
                }
                if (hasLocalTarget && hasPossibleMove) return false;
            }
        }

        // Drop history that could overwrite remote edits.
        for (const stack of [history, future]) {
            for (let i = stack.length - 1; i >= 0; i--) {
                if (updates.has(stack[i].paragraph)) stack.splice(i, 1);
            }
        }
        typing = null;
        for (const [paragraph, { text, format, mixed, mixedProperties, formatFingerprint, typeface }] of updates) {
            const textChanged = text !== paragraph.text;
            paragraph.saved = text;
            paragraph.savedFormat = format;
            paragraph.format = { ...format };
            paragraph.mixed = mixed;
            paragraph.mixedProperties = mixedProperties;
            paragraph.formatFingerprint = formatFingerprint;
            paragraph.typeface = typeface;
            setText(paragraph, text);
            updateParagraphStyle(paragraph);
            const field = fields.get(paragraph);
            if (field && textChanged) field.value = text;
        }
        if (updates.size) refreshFind();
        updateFormatControls();
        if (presenting && updates.size) render(canvas, deck.slides[index], false);
        return true;
    }

    // The POST response is a fresh read of the saved package. Keep local paragraph
    // objects and focused fields alive so history, selection and later edits survive.
    function rebase(saved, changes) {
        const mismatch = () => Object.assign(new Error('The saved slide layout changed.'), { status: 409 });
        if (saved.slides.length !== savingCount) throw mismatch();
        const updates = new Map();
        for (const change of changes) {
            if (!change.shape) continue;
            const local = deck.slides[change.slide].shapes;
            const number = local.findIndex(s => s.id === change.shape);
            const shape = local[number];
            if (!updates.has(shape)) {
                const shapes = saved.slides[change.slide].shapes;
                let result;
                if (change.shape < 0) {
                    // Materialized placeholders receive real shape IDs.
                    const created = shapes.filter(s => s.id > 0 && !local.some(old => old.id === s.id));
                    created.sort((a, b) => a.y - b.y);
                    result = created.find(s => s.role === change.shape) ??
                        (change.shape === -1 ? created[0] : created.at(-1));
                } else {
                    const matches = shapes.filter(s => s.id === change.shape);
                    if (matches.length === 1 && sameGroupPath(shape, matches[0])) result = matches[0];
                }
                if (!result || result.paragraphs.length !== shape.paragraphs.length) throw mismatch();
                updates.set(shape, { number, result, slide: change.slide, sent: new Map() });
            }
            const { result, sent } = updates.get(shape);
            const paragraph = result.paragraphs[change.paragraph];
            if (paragraph?.text !== change.text) throw mismatch();
            const format = effectiveFormat(result, paragraph.format);
            if (Object.entries(change.format ?? {}).some(([key, value]) => format[key] !== value)) {
                throw Object.assign(new Error('The saved paragraph formatting changed.'), { status: 409 });
            }
            sent.set(change.paragraph, change);
        }
        for (const [shape, { number, result, slide, sent }] of updates) {
            Object.assign(shape, result, { paragraphs: shape.paragraphs });
            const miniature = thumbnails.get(rail.children[slide])?.preview.children[number];
            if (miniature) layout(miniature, shape);
            if (slide === index) layout(canvas.children[number], shape);
            shape.paragraphs.forEach((paragraph, p) => {
                const change = sent.get(p);
                const remote = result.paragraphs[p];
                const format = effectiveFormat(shape, remote.format);
                for (const key of formatKeys) {
                    const posted = change?.format?.[key];
                    if (paragraph.format[key] === (posted ?? paragraph.savedFormat[key]) &&
                        (posted !== undefined || !paragraph.forceFormat.has(key))) {
                        paragraph.format[key] = format[key];
                        paragraph.forceFormat.delete(key);
                    }
                }
                paragraph.saved = change?.text ?? paragraph.saved;
                paragraph.savedFormat = format;
                paragraph.mixed = remote.mixed;
                paragraph.mixedProperties = remote.mixedProperties;
                paragraph.formatFingerprint = remote.formatFingerprint;
                paragraph.typeface = remote.typeface;
                for (const key of paragraph.forceFormat) {
                    if (!isMixedProperty(paragraph, key)) paragraph.forceFormat.delete(key);
                }
                trackChange(paragraph);
                updateParagraphStyle(paragraph);
            });
        }
        if (presenting && updates.size) render(canvas, deck.slides[index], false);
        updateFormatControls();
        saved.slides.forEach(({ slideId }, i) => {
            if (slideId != null) deck.slides[i].slideId = slideId;
        });
        // The API cannot delete a committed slide or restore an imported size outside the edit range.
        for (let i = history.length - 1; i >= 0; i--) {
            const action = history[i];
            if (action.append && action.slide < savingCount ||
                action.key === 'fontSize' && !editableSize(action.before) &&
                action.paragraph.savedFormat.fontSize !== action.before) history.splice(i, 1);
        }
    }

    function postChanges(attempt, changes) {
        const body = JSON.stringify({ version, changes });
        if (changes.length > 1000 || textEncoder.encode(body).length > 2 * 1024 * 1024) {
            throw new Error('A save can include up to 1,000 changes and 2 MiB. Undo some edits and try again.');
        }
        // The first edit to a character property can replace run values that the editor never received.
        savingMixedFormatBarrier = history.findLast(action => action.force && !action.wasForced &&
            action.paragraph.forceFormat.has(action.key));
        updateControls();
        const headers = { Accept: 'application/json', 'Content-Type': 'application/json', 'X-CellBridge-CSRF': csrfToken };
        const previousImages = revisionImages;
        if (previousImages) headers['X-CellBridge-Image-Digest'] = previousImages.digest;
        return attempt.post(() => request({ method: 'POST', headers, body }, previousImages));
    }

    async function runEdit(command) {
        if (!mayAuthor() || composingField || sizeDraft()) return false;
        const initiator = document.activeElement;
        const job = { edit: { ...command, slide: index } };
        authoring = job;
        typing = null;
        for (const field of fields.values()) field.readOnly = true;
        updateFormatControls();
        updateControls();
        session.changed();
        try {
            await session.flush({ explicit: true });
            if (!job.completed && byId('notice').hidden && !session.recoveryMessage) {
                showError('The command was not saved. Check the connection and save any pending text before trying again.', false);
            }
            return Boolean(job.completed);
        } finally {
            authoring = undefined;
            for (const field of fields.values()) field.readOnly = false;
            updateFormatControls();
            updateControls();
            if (job.focusHandle) objectFrame?.querySelector(`[data-handle="${job.focusHandle}"]`)?.focus({ preventScroll: true });
            else if (document.activeElement === document.body && initiator.matches(':enabled')) initiator.focus({ preventScroll: true });
            if (!textDirty()) session.changed();
        }
    }

    async function saveAuthoring(attempt) {
        const job = authoring;
        const edit = job.edit;
        // A structural command is valid only for the version and native IDs it was prepared against.
        // Never rebase or automatically resend it after a conflict.
        byId('notice').hidden = true;
        try {
            if (job.interveningRevision) {
                showError('The presentation changed while saving text. Review the current slide, then try the command again.', false);
                return false;
            }
            const headers = { Accept: 'application/json', 'Content-Type': 'application/json', 'X-CellBridge-CSRF': csrfToken };
            const previousImages = revisionImages;
            if (previousImages) headers['X-CellBridge-Image-Digest'] = previousImages.digest;
            const body = JSON.stringify({ version, edit });
            const data = await attempt.post(() => request({ method: 'POST', headers, body }, previousImages));
            install(data, edit);
            job.completed = true;
            return true;
        } catch (error) {
            if (session.isSaveUnavailable(error)) return false;
            const conflict = error.status === 409;
            failure = { conflict };
            showError(session.recoveryMessage || error.message + (conflict ? ' Copy your edits before reloading.' : ''), false);
            return false;
        } finally {
            job.edit = undefined;
        }
    }

    async function save(automatic, attempt) {
        if (!canEdit || failure?.conflict) return false;
        if (!textDirty() && authoring?.edit) return saveAuthoring(attempt);
        let changes = pendingChanges();
        savingCount = deck.slides.length;
        typing = failure = null;
        byId('notice').hidden = true;
        updateControls();
        try {
            let data;
            try {
                data = await postChanges(attempt, changes);
            } catch (error) {
                if (error.status !== 409) throw error;
                attempt.checkSavePermission();
                if (typeof mergeScope !== 'string' || !mergeScope) throw error;
                const fresh = await request().catch(() => null);
                attempt.checkSavePermission();
                if (!fresh || fresh.mergeScope !== mergeScope || !fresh.canEdit || fresh.deck.readOnly ||
                    !mergeRemote(fresh.deck, changes)) throw error;
                if (authoring) authoring.interveningRevision = true;
                useRevision(fresh);
                changes = pendingChanges();
                updateControls();
                if (changes.length) data = await postChanges(attempt, changes);
            }
            if (data) {
                const barrier = history.lastIndexOf(savingMixedFormatBarrier);
                if (barrier >= 0) history.splice(0, barrier + 1);
                rebase(data.deck, changes);
                useRevision(data);
            }
            if (!canEdit) selectSlide(index);
            autosaved = automatic;
            if (dirty()) session.changed();
            return true;
        } catch (error) {
            if (session.isSaveUnavailable(error)) return false;
            const conflict = error.status === 409;
            failure = { conflict };
            const message = session.recoveryMessage || error.message + (conflict ? ' Copy your edits before reloading.' : '');
            showError(message, !conflict && !session.recoveryMessage);
            return false;
        } finally {
            savingCount = 0;
            savingMixedFormatBarrier = undefined;
            updateControls();
        }
    }

    function revealControls() {
        window.clearTimeout(hideControls);
        document.body.classList.remove('idle');
        hideControls = window.setTimeout(() => document.body.classList.add('idle'), 2500);
    }

    function present() {
        if (authoring) return;
        closeFind(false);
        presenting = true;
        document.body.classList.add('presenting');
        document.addEventListener('pointermove', revealControls);
        revealControls();
        selectSlide(index);
        canvas.focus();
        document.documentElement.requestFullscreen?.()?.catch(() => {});
    }

    function exitPresentation() {
        presenting = false;
        window.clearTimeout(hideControls);
        document.removeEventListener('pointermove', revealControls);
        document.body.classList.remove('presenting', 'idle');
        if (document.fullscreenElement) document.exitFullscreen()?.catch(() => {});
        selectSlide(index);
        byId('present').focus();
    }

    function openCellEditor() {
        if (!mayAuthor() || !activeCell || !selectedShape?.table?.canEdit) return;
        byId('cell-text').value = activeCell.text;
        openAuthoringDialog(cellDialog);
    }

    function openAuthoringDialog(dialog) {
        if (!mayAuthor()) return;
        dialog.querySelector('.dialog-error').textContent = '';
        dialog.showModal();
    }

    function bindAuthoringDialog(dialog, getEdit) {
        const form = dialog.querySelector('form');
        const message = document.createElement('p');
        message.className = 'dialog-error';
        message.setAttribute('role', 'status');
        form.querySelector('.dialog-actions').before(message);
        form.addEventListener('submit', async event => {
            event.preventDefault();
            if (event.submitter?.value === 'cancel') {
                if (!authoring) dialog.close();
                return;
            }
            if (!mayAuthor() || event.isComposing || !form.reportValidity()) return;
            const edit = getEdit();
            if (!edit) {
                message.textContent = 'Use up to 100 rows and columns and 2,500 cells per table.';
                return;
            }
            for (const button of form.querySelectorAll('button')) button.disabled = true;
            const text = form.querySelector('textarea, input[type="text"]');
            if (text) text.readOnly = true;
            message.textContent = 'Saving…';
            try {
                if (await runEdit(edit)) dialog.close();
                else message.textContent = byId('notice').hidden ? 'The command was not saved.' : byId('message').textContent;
            } finally {
                for (const button of form.querySelectorAll('button')) button.disabled = button.value !== 'cancel' && !mayAuthor();
                if (text) text.readOnly = false;
            }
        });
        dialog.addEventListener('cancel', event => { if (authoring) event.preventDefault(); });
    }

    function tableEdit(kind, fields) {
        return { kind, shape: selectedShape.id, ...fields };
    }

    function tableAction(kind) {
        if (!mayAuthor() || !activeCell || !selectedShape?.table?.canEdit) return;
        const { row, column, rowSpan, colSpan } = activeCell;
        const edits = {
            rowBefore: ['tableInsertRow', { row }], rowAfter: ['tableInsertRow', { row: row + rowSpan }],
            columnBefore: ['tableInsertColumn', { column }], columnAfter: ['tableInsertColumn', { column: column + colSpan }],
            tableDeleteRow: [kind, { row }], tableDeleteColumn: [kind, { column }],
            tableMerge: [kind, rangeForCells()], tableSplit: [kind, { row, column }],
        };
        if (Object.hasOwn(edits, kind)) void runEdit(tableEdit(...edits[kind]));
    }

    function objectAction(kind) {
        if (!selectedShape || selectedShape.groupPath || !kind) return;
        void runEdit({ kind: kind === 'deleteObject' && selectedShape.table ? 'tableDelete' : kind, shape: selectedShape.id });
    }

    async function insertImage(file) {
        if (!file || !mayAuthor() || pickedImage !== deck.slides[index]) return;
        const slide = pickedImage;
        if (file.size === 0 || file.size >= 1.4 * 1024 * 1024 ||
            !(file.type ? /^(image\/png|image\/jpeg)$/.test(file.type) : /\.(png|jpe?g)$/i.test(file.name))) {
            showError('Choose a PNG or JPEG picture under 1.4 MiB.', false);
            return;
        }
        choosingImage = true;
        updateControls();
        let data;
        try {
            data = await new Promise((resolve, reject) => {
                const reader = new FileReader();
                reader.onload = () => resolve(reader.result.slice(reader.result.indexOf(',') + 1));
                reader.onerror = reader.onabort = reject;
                reader.readAsDataURL(file);
            });
        } catch {
            showError('The browser could not read this picture.', false);
        } finally {
            choosingImage = false;
            updateControls();
        }
        if (data && slide === deck?.slides[index]) void runEdit({ kind: 'insertImage', data });
    }

    function objectKey(event, key) {
        if (!selectedShape || !canvas.contains(event.target) ||
            !event.target.matches('.selectable, .object-handle, td[data-row]')) return false;
        const { target } = event;
        if (key === 'escape') {
            selectObject(undefined);
            canvas.focus({ preventScroll: true });
            return true;
        }
        const tableCell = target.matches('td[data-row]');
        if (key === 'enter' && tableCell) {
            openCellEditor();
            return true;
        }
        if (key === 'enter' && target.matches('.selectable')) {
            const cell = activeCell && target.querySelector(`[data-row="${activeCell.row}"][data-column="${activeCell.column}"]`);
            (cell ?? target.querySelector('textarea') ?? target).focus({ preventScroll: true });
            return true;
        }
        if (key === 'delete' && !tableCell) {
            if (mayAuthor()) objectAction('deleteObject');
            return true;
        }
        const vector = { arrowleft: [-1, 0], arrowright: [1, 0], arrowup: [0, -1], arrowdown: [0, 1] }[key];
        if (!vector) return false;
        const [dx, dy] = vector;
        if (tableCell && activeCell) {
            const row = activeCell.row + (dy > 0 ? activeCell.rowSpan : dy);
            const column = activeCell.column + (dx > 0 ? activeCell.colSpan : dx);
            selectCell(row, column, event.shiftKey);
            objects.get(selectedShape).querySelector(`[data-row="${activeCell.row}"][data-column="${activeCell.column}"]`)?.focus({ preventScroll: true });
        } else if (mayAuthor()) {
            const edge = target.dataset.handle ?? 'move';
            const step = event.shiftKey ? 10 : 1;
            if (canTransform(selectedShape, edge))
                transformObject(selectedShape, transformBounds(selectedShape, edge, dx * step, dy * step));
        }
        return true;
    }

    window.addEventListener('pagehide', () => {
        pageAway = true;
        thumbnailObserver?.disconnect();
        thumbnailObserver?.takeRecords();
    });
    window.addEventListener('pageshow', () => {
        if (!pageAway) return;
        pageAway = false;
        if (!thumbnailObserver) return;
        for (const button of thumbnails.keys()) thumbnailObserver.observe(button);
    });
    document.addEventListener('fullscreenchange', () => {
        if (presenting && !document.fullscreenElement) exitPresentation();
    });
    canvas.addEventListener('focus', () => selectParagraph(undefined));
    canvas.addEventListener('click', event => {
        // Inserting the handles on focus can change the eventual click target.
        if (event.target === canvas && event.detail > 0 && !pointerDownOnCanvas) return;
        if (event.target === canvas || event.target.matches('p')) selectParagraph(undefined);
        if (event.target === canvas && !authoring && !gesture) selectObject(undefined);
    });
    canvas.addEventListener('pointerdown', event => { pointerDownOnCanvas = event.target === canvas; });
    canvas.addEventListener('pointermove', moveGesture);
    for (const type of ['pointerup', 'pointercancel', 'lostpointercapture']) canvas.addEventListener(type, finishGesture);
    formatTools.addEventListener('mousedown', event => {
        if (event.button === 0 && document.activeElement === fields.get(activeParagraph) &&
            event.target.closest('button, #text-color')) event.preventDefault();
    });
    for (const button of marks) {
        button.addEventListener('click', () => applyFormat(button.id, !activeParagraph?.format[button.id]));
    }
    for (const button of alignments) {
        button.addEventListener('click', () => applyFormat('align', button.dataset.align));
    }
    colorInput.addEventListener('change', () => applyFormat('color', colorInput.value.toUpperCase()));
    function commitSize(restoreFocus) {
        const size = sizeInput.valueAsNumber;
        if (editableSize(size)) applyFormat('fontSize', Math.round(size * 100) / 100, restoreFocus);
        showSize();
    }
    sizeInput.addEventListener('change', () => commitSize(document.activeElement === sizeInput));
    sizeInput.addEventListener('keydown', event => {
        if (event.key === 'Enter') commitSize(true);
        else if (event.key === 'Escape') {
            showSize();
            fields.get(activeParagraph)?.focus({ preventScroll: true });
        } else return;
        event.preventDefault();
    });
    byId('present').addEventListener('click', present);
    byId('exit').addEventListener('click', exitPresentation);
    byId('new-slide').addEventListener('click', append);
    slideActions.addEventListener('change', () => {
        const kind = slideActions.value;
        slideActions.value = '';
        if (slideActions.disabled) return;
        if (kind === 'earlier' || kind === 'later') {
            void runEdit({ kind: 'slideMove', target: index + (kind === 'earlier' ? -1 : 1) });
        } else if (kind) void runEdit({ kind });
    });
    objectActions.addEventListener('change', () => {
        const kind = objectActions.value;
        objectActions.value = '';
        objectAction(kind);
    });
    byId('insert-shape').addEventListener('click', () => openAuthoringDialog(shapeDialog));
    byId('shape-type').addEventListener('change', event => { byId('shape-fill').disabled = event.target.value === 'textBox'; });
    bindAuthoringDialog(shapeDialog, () => {
        const type = byId('shape-type').value;
        const text = byId('shape-text').value;
        return { kind: 'insertShape', type, ...(text && { text }),
            ...(type !== 'textBox' && { color: byId('shape-fill').value.toUpperCase() }) };
    });
    byId('insert-table').addEventListener('click', () => openAuthoringDialog(tableDialog));
    bindAuthoringDialog(tableDialog, () => {
        const rows = byId('table-rows').valueAsNumber, columns = byId('table-columns').valueAsNumber;
        if (rows * columns <= 2500) return { kind: 'tableInsert', rows, columns };
    });
    byId('insert-image').addEventListener('click', () => {
        pickedImage = deck.slides[index];
        byId('image-file').click();
    });
    byId('image-file').addEventListener('change', event => {
        const [file] = event.target.files;
        event.target.value = '';
        void insertImage(file);
    });
    byId('table-edit-cell').addEventListener('click', openCellEditor);
    bindAuthoringDialog(cellDialog, () => tableEdit('tableText', {
        row: activeCell.row, column: activeCell.column, text: byId('cell-text').value,
    }));
    tableActions.addEventListener('change', () => {
        const kind = tableActions.value;
        tableActions.value = '';
        tableAction(kind);
    });
    for (const [id, kind, property, coordinate] of [
        ['table-height', 'tableRowHeight', 'height', 'row'],
        ['table-width', 'tableColumnWidth', 'width', 'column'],
        ['table-fill', 'tableFill', 'color'],
        ['table-border', 'tableBorder', 'color'],
    ]) {
        byId(id).addEventListener('change', event => {
            if (!mayAuthor() || !activeCell) return;
            const input = event.target;
            if (!input.checkValidity() || !input.value) {
                input.reportValidity();
                return;
            }
            const { row, column } = activeCell;
            void runEdit(tableEdit(kind, coordinate ? {
                [coordinate]: activeCell[coordinate], [property]: input.valueAsNumber,
            } : { row, column, color: input.value.toUpperCase() }));
        });
    }
    byId('undo').addEventListener('click', () => moveHistory(false));
    byId('redo').addEventListener('click', () => moveHistory(true));
    byId('save').addEventListener('click', () => session.flush({ explicit: true }));
    byId('retry').addEventListener('click', () => deck ? session.flush() : load());
    byId('previous').addEventListener('click', () => selectSlide(index - 1));
    byId('next').addEventListener('click', () => selectSlide(index + 1));
    byId('zoom').addEventListener('change', event => document.body.style.setProperty('--zoom', event.target.value));
    findButton.addEventListener('click', openFind);
    findText.addEventListener('input', event => { if (!event.isComposing) refreshFind(true); });
    findText.addEventListener('compositionend', () => refreshFind(true));
    findPrevious.addEventListener('click', () => moveFind(-1));
    findNext.addEventListener('click', () => moveFind(1));
    byId('find-close').addEventListener('click', () => closeFind());
    document.addEventListener('keydown', event => {
        if (!deck || authoring || event.isComposing || event.altKey || event.defaultPrevented || event.target.closest?.('dialog')) return;
        const key = event.key.toLowerCase();
        if (event.ctrlKey || event.metaKey) {
            if (key === 'f' && !event.shiftKey && !presenting) openFind();
            else if (key === 's') session.flush({ explicit: true });
            else if (!event.shiftKey && event.target === fields.get(activeParagraph) &&
                (key === 'b' || key === 'i')) {
                const mark = key === 'b' ? 'bold' : 'italic';
                applyFormat(mark, !activeParagraph.format[mark]);
            } else if (event.target instanceof HTMLInputElement) return;
            else if (!presenting && (key === 'z' || key === 'y')) moveHistory(key === 'y' || event.shiftKey);
            else return;
        } else if (key === 'escape' && gesture) cancelGesture();
        else if (key === 'escape' && !findBar.hidden) closeFind();
        else if (key === 'enter' && event.target === findText) moveFind(event.shiftKey ? -1 : 1);
        else if (event.target instanceof HTMLTextAreaElement) {
            if (key === 'escape') canvas.focus();
            else if (key === 'enter') {
                const inputs = [...fields.values()];
                const next = inputs.indexOf(event.target) + (event.shiftKey ? -1 : 1);
                (inputs[next] ?? canvas).focus();
            } else return;
        } else if (event.target instanceof HTMLSelectElement || event.target instanceof HTMLInputElement) return;
        else if (objectKey(event, key)) { /* The selected object handled the key. */ }
        else if (presenting && key === 'escape') exitPresentation();
        else if (['arrowleft', 'arrowup', 'pageup'].includes(key)) selectSlide(index - 1);
        else if (['arrowright', 'arrowdown', 'pagedown'].includes(key) ||
            (presenting && key === ' ' && !(event.target instanceof HTMLButtonElement))) selectSlide(index + 1);
        else if (key === 'home') selectSlide(0);
        else if (key === 'end') selectSlide(deck.slides.length - 1);
        else return;
        event.preventDefault();
    });

    void load();
})();
