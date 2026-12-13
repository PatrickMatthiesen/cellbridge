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
    const mixedHint = byId('format-mixed');
    mixedHint.title = 'Formatting applies to the whole paragraph. After a mixed property is changed and saved, Undo cannot restore its original values.';
    const marks = ['bold', 'italic'].map(byId);
    const alignments = [...formatTools.querySelectorAll('[data-align]')];
    const characterFormatKeys = ['bold', 'italic', 'fontSize', 'color'];
    const formatKeys = [...characterFormatKeys, 'align'];
    const distributedAlignments = ['dist', 'thaiDist'];
    const justifiedAlignments = ['just', 'justLow', ...distributedAlignments];
    const supportedAlignments = ['left', 'center', 'right', ...justifiedAlignments];
    const defaultColor = '#1D2736';
    const editableSize = value => value >= 1 && value <= 400;
    const history = [];
    const future = [];
    const changed = new Set();
    const previews = new WeakMap();
    const fields = new Map();
    let deck;
    let version;
    let csrfToken;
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

    const dirty = () => changed.size > 0 || (deck?.slides.length ?? 0) > savedCount;
    const session = window.CellBridgeSession({ dirty, save });

    function setStatus(state, message) {
        status.dataset.state = state;
        if (status.textContent !== message) status.textContent = message;
    }

    function updateControls() {
        const last = history.at(-1);
        const committing = savingCount && (last?.append && last.slide < savingCount ||
            last?.key === 'fontSize' && !editableSize(last.before) || last === savingMixedFormatBarrier);
        byId('undo').disabled = !canEdit || !last || Boolean(committing);
        byId('redo').disabled = !canEdit || !future.length;
        byId('new-slide').disabled = !canEdit || deck.slides.length >= 256;
        byId('save').disabled = !canEdit || !dirty() || !!savingCount || !!failure?.conflict || Boolean(session.recoveryMessage);
        if (savingCount) setStatus('saving', 'Saving…');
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
        session.changed();
    }

    function setText(paragraph, text) {
        paragraph.text = text;
        trackChange(paragraph);
        previews.get(paragraph).textContent = text;
        const field = fields.get(paragraph);
        if (field) field.parentElement.dataset.text = text;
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
        const format = activeParagraph?.format;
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
        if (field) layoutText(field.parentElement, paragraph.format);
        layoutText(previews.get(paragraph), paragraph.format);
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
        if (!canEdit || presenting || !paragraph) return;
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
                rail.lastElementChild.remove();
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
        return prepareParagraphs({ shapes: [shape(-1, .1, .18, 40), shape(-2, .31, .55, 24)], hasUnsupportedContent: false });
    }

    function addSlide(slide) {
        deck.slides.push(slide);
        addThumbnail(slide, deck.slides.length - 1);
        selectSlide(deck.slides.length - 1);
        canvas.querySelector('textarea')?.focus();
    }

    function append() {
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
        field.maxLength = 32767;
        field.value = paragraph.text;
        field.placeholder = label === 'Title' ? 'Click to add title' : 'Click to add text';
        field.setAttribute('aria-label', label);
        field.addEventListener('input', event => edit(event, paragraph));
        field.addEventListener('focus', () => selectParagraph(paragraph));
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
        layoutText(wrapper, paragraph.format);
        return wrapper;
    }

    function layout(element, shape) {
        const percent = value => String(100 * value) + '%';
        Object.assign(element.style, {
            left: percent(shape.x / deck.width), top: percent(shape.y / deck.height),
            width: percent(shape.width / deck.width), height: percent(shape.height / deck.height),
        });
    }

    function layoutText(element, format) {
        Object.assign(element.style, {
            fontSize: String(100 * format.fontSize / deck.width) + 'cqw',
            fontWeight: format.bold ? '700' : '400', fontStyle: format.italic ? 'italic' : 'normal',
            color: format.color,
            textAlign: justifiedAlignments.includes(format.align) ? 'justify' : format.align,
            textAlignLast: distributedAlignments.includes(format.align) ? 'justify' : '',
        });
    }

    function render(target, slide, miniature) {
        target.replaceChildren();
        const editing = !miniature && !presenting && canEdit;
        slide.shapes.forEach((shape, number) => {
            const box = document.createElement('div');
            box.className = 'shape';
            layout(box, shape);
            shape.paragraphs.forEach((paragraph, p) => {
                if (editing && !paragraph.readOnly) {
                    const label = shape.id === -1 ? 'Title' : shape.id === -2 ? 'Body' :
                        `Text box ${number + 1}, paragraph ${p + 1}`;
                    box.append(editor(paragraph, label));
                    box.classList.add('editable');
                } else {
                    const line = document.createElement('p');
                    line.textContent = paragraph.text;
                    layoutText(line, paragraph.format);
                    if (miniature) previews.set(paragraph, line);
                    if (editing) line.title = 'Read-only paragraph';
                    box.append(line);
                }
            });
            if (box.classList.contains('editable')) box.addEventListener('click', event => {
                if (event.target === box) box.querySelector('textarea').focus();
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
        render(preview, slide, true);
        button.append(preview);
        button.addEventListener('click', () => selectSlide(number));
        rail.append(button);
    }

    function selectSlide(number, reveal = true) {
        const count = deck.slides.length;
        index = Math.max(0, Math.min(number, count - 1));
        const slide = deck.slides[index];
        rail.querySelector('[aria-current]')?.removeAttribute('aria-current');
        const selected = rail.children[index];
        selected?.setAttribute('aria-current', 'true');
        if (reveal && !presenting && selected) {
            if (rail.contains(document.activeElement)) selected.focus({ preventScroll: true });
            selected.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
        }
        byId('position').value = count ? `Slide ${index + 1} of ${count}` : 'No slides';
        byId('previous').disabled = index === 0;
        byId('next').disabled = index + 1 >= count;
        byId('present').disabled = byId('zoom').disabled = !count;
        byId('unsupported').hidden = !slide?.hasUnsupportedContent &&
            !(canEdit && slide?.shapes.some(shape => shape.paragraphs.some(p => p.readOnly)));
        byId('empty').hidden = !!count;
        canvas.hidden = !count;
        canvas.setAttribute('aria-label', 'Slide ' + (index + 1));
        selectParagraph(undefined);
        fields.clear();
        typing = null;
        if (slide) render(canvas, slide, false);
        else canvas.replaceChildren();
    }

    function validShape(shape) {
        return Number.isInteger(shape?.id) &&
            [shape.x, shape.y, shape.width, shape.height, shape.fontSize].every(Number.isFinite) &&
            Array.isArray(shape.paragraphs) && shape.paragraphs.every(paragraph =>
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

    async function request(options) {
        const response = await fetch(document.body.dataset.apiUrl, {
            cache: 'no-store', credentials: 'same-origin', headers: { Accept: 'application/json' }, ...options,
            redirect: options?.method === 'POST' ? 'manual' : 'follow',
        });
        const data = await response.json().catch(() => null);
        if (!response.ok || typeof data?.name !== 'string' || !Array.isArray(data.deck?.slides)
            || !Number.isFinite(data.deck.width) || data.deck.width <= 0
            || !Number.isFinite(data.deck.height) || data.deck.height <= 0
            || !data.deck.slides.every(slide => Array.isArray(slide?.shapes) && slide.shapes.every(validShape))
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
        mergeScope = data.mergeScope;
        presenceScope = data.presenceScope;
        canWrite = data.canWrite;
        canEdit = data.canEdit && !data.deck.readOnly;
        savedCount = data.deck.slides.length;
        byId('document-name').textContent = byId('document-name').title = data.name;
        document.title = data.name + ' · CellBridge';
    }

    function showError(message, retry) {
        byId('message').textContent = message;
        byId('retry').hidden = !retry;
        byId('notice').hidden = false;
    }

    function busy() {
        if (savingCount || failure?.conflict || session.recoveryMessage || composingField) return true;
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
        if (shape.id > 0) return nextSlide.shapes.find(next => next.id === shape.id);
        if (shape.role == null || previousSlide.slideId == null || nextSlide.slideId !== previousSlide.slideId) return;

        const matches = nextSlide.shapes.filter(next => next.role === shape.role);
        if (matches.length === 1) return matches[0];
    }

    function install(data) {
        const previousIndex = index;
        const previousSlides = deck?.slides;
        const previousSlide = previousSlides?.[previousIndex];
        const active = document.activeElement;
        const thumbnail = [...rail.children].indexOf(active);
        const previousField = fields.get(activeParagraph);
        const shape = previousField && previousSlide?.shapes.find(shape => shape.paragraphs.includes(activeParagraph));
        const scroll = [rail, stage].map(element => [element, element.scrollLeft, element.scrollTop]);
        const paragraphIndex = shape?.paragraphs.indexOf(activeParagraph);
        const selection = shape && [previousField.selectionStart, previousField.selectionEnd, previousField.selectionDirection];
        const fieldScroll = shape && { scrollLeft: previousField.scrollLeft, scrollTop: previousField.scrollTop };
        const box = shape && previousField.closest('.shape');
        const boxScroll = box && { scrollLeft: box.scrollLeft, scrollTop: box.scrollTop };

        deck = data.deck;
        useRevision(data);
        changed.clear();
        history.length = future.length = 0;
        failure = null;
        autosaved = false;
        document.body.style.setProperty('--ratio', deck.width / deck.height);
        rail.replaceChildren();
        deck.slides.forEach((slide, i) => addThumbnail(prepareParagraphs(slide), i));
        const nextIndex = refreshedIndex(previousSlide, previousIndex, deck.slides);
        selectSlide(nextIndex < 0 ? previousIndex : nextIndex, false);
        updateControls();
        byId('notice').hidden = true;

        if (shape) {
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
                Object.assign(field.closest('.shape'), boxScroll);
            } else if (!canvas.hidden && (active === previousField || focusedTool)) canvas.focus({ preventScroll: true });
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
            rail.replaceChildren();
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

    function sameShape(local, remote) {
        return remote && local.id === remote.id && local.x === remote.x && local.y === remote.y &&
            local.width === remote.width && local.height === remote.height && local.role === remote.role &&
            local.paragraphs.length === remote.paragraphs.length &&
            local.paragraphs.every((p, i) => p.readOnly === remote.paragraphs[i].readOnly);
    }

    function mergeRemote(fresh, sent) {
        // Appending a slide or materializing a placeholder changes package structure.
        if (sent.some(change => change.shape <= 0) || deck.slides.length !== savedCount ||
            fresh.slides.length !== savedCount || deck.width !== fresh.width || deck.height !== fresh.height) return false;

        const address = (slide, shape, paragraph) => `${slide}/${shape}/${paragraph}`;
        const sentTargets = new Set(sent.map(change => address(change.slide, change.shape, change.paragraph)));
        const updates = new Map();
        for (const [slide, local] of deck.slides.entries()) {
            const remote = fresh.slides[slide];
            if (local.hasUnsupportedContent !== remote.hasUnsupportedContent || local.shapes.length !== remote.shapes.length ||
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
                    const { text, mixed, formatFingerprint } = remoteParagraph;
                    const nextFormat = effectiveFormat(next, remoteParagraph.format);
                    if (text === paragraph.saved && Boolean(mixed) === Boolean(paragraph.mixed) &&
                        (formatFingerprint ?? null) === (paragraph.formatFingerprint ?? null) &&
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
        for (const [paragraph, { text, format, mixed, mixedProperties, formatFingerprint }] of updates) {
            const textChanged = text !== paragraph.text;
            paragraph.saved = text;
            paragraph.savedFormat = format;
            paragraph.format = { ...format };
            paragraph.mixed = mixed;
            paragraph.mixedProperties = mixedProperties;
            paragraph.formatFingerprint = formatFingerprint;
            setText(paragraph, text);
            updateParagraphStyle(paragraph);
            const field = fields.get(paragraph);
            if (field && textChanged) field.value = text;
        }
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
                let result = shapes.find(s => s.id === change.shape);
                if (change.shape < 0) {
                    // Materialized placeholders receive real shape IDs.
                    const created = shapes.filter(s => s.id > 0 && !local.some(old => old.id === s.id));
                    created.sort((a, b) => a.y - b.y);
                    result = created.find(s => s.role === change.shape) ??
                        (change.shape === -1 ? created[0] : created.at(-1));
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
            layout(rail.children[slide].querySelector('.slide').children[number], shape);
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
        if (changes.length > 1000 || new TextEncoder().encode(body).length > 2 * 1024 * 1024) {
            throw new Error('A save can include up to 1,000 changes and 2 MiB. Undo some edits and try again.');
        }
        // The first edit to a character property can replace run values that the editor never received.
        savingMixedFormatBarrier = history.findLast(action => action.force && !action.wasForced &&
            action.paragraph.forceFormat.has(action.key));
        updateControls();
        return attempt.post(() => request({
            method: 'POST',
            headers: { Accept: 'application/json', 'Content-Type': 'application/json', 'X-CellBridge-CSRF': csrfToken },
            body,
        }));
    }

    async function save(automatic, attempt) {
        if (!canEdit || failure?.conflict) return false;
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

    document.addEventListener('fullscreenchange', () => {
        if (presenting && !document.fullscreenElement) exitPresentation();
    });
    canvas.addEventListener('focus', () => selectParagraph(undefined));
    canvas.addEventListener('click', event => {
        if (event.target === canvas || event.target.matches('p')) selectParagraph(undefined);
    });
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
    byId('undo').addEventListener('click', () => moveHistory(false));
    byId('redo').addEventListener('click', () => moveHistory(true));
    byId('save').addEventListener('click', () => session.flush({ explicit: true }));
    byId('retry').addEventListener('click', () => deck ? session.flush() : load());
    byId('previous').addEventListener('click', () => selectSlide(index - 1));
    byId('next').addEventListener('click', () => selectSlide(index + 1));
    byId('zoom').addEventListener('change', event => document.body.style.setProperty('--zoom', event.target.value));
    document.addEventListener('keydown', event => {
        if (!deck || event.isComposing || event.altKey || event.defaultPrevented) return;
        const key = event.key.toLowerCase();
        if (event.ctrlKey || event.metaKey) {
            if (key === 's') session.flush({ explicit: true });
            else if (!event.shiftKey && event.target === fields.get(activeParagraph) &&
                (key === 'b' || key === 'i')) {
                const mark = key === 'b' ? 'bold' : 'italic';
                applyFormat(mark, !activeParagraph.format[mark]);
            } else if (event.target instanceof HTMLInputElement) return;
            else if (!presenting && (key === 'z' || key === 'y')) moveHistory(key === 'y' || event.shiftKey);
            else return;
        } else if (event.target instanceof HTMLTextAreaElement) {
            if (key === 'escape') canvas.focus();
            else if (key === 'enter') {
                const inputs = [...fields.values()];
                const next = inputs.indexOf(event.target) + (event.shiftKey ? -1 : 1);
                (inputs[next] ?? canvas).focus();
            } else return;
        } else if (event.target instanceof HTMLSelectElement || event.target instanceof HTMLInputElement) return;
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
