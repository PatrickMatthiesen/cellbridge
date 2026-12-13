(() => {
    'use strict';

    const byId = id => document.getElementById(id);
    const canvas = byId('canvas');
    const stage = canvas.parentElement;
    const rail = byId('thumbnails');
    const status = byId('save-status');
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
    let autosaved = false;
    let failure;
    let presenting = false;
    let hideControls;
    let typing;
    let composingField;

    const dirty = () => changed.size > 0 || (deck?.slides.length ?? 0) > savedCount;
    const session = window.CellBridgeSession({ dirty, save });

    function setStatus(state, message) {
        status.dataset.state = state;
        if (status.textContent !== message) status.textContent = message;
    }

    function updateControls() {
        const last = history.at(-1);
        byId('undo').disabled = !canEdit || !last || (last.append && last.slide < savingCount);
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
        if (text === paragraph.saved) changed.delete(paragraph);
        else changed.add(paragraph);
        previews.get(paragraph).textContent = text;
        const field = fields.get(paragraph);
        if (field) field.parentElement.dataset.text = text;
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
            field.value = redo ? action.after : action.before;
            setText(action.paragraph, field.value);
            field.focus();
        }
        notifyChange();
    }

    function blankSlide() {
        const { width, height } = deck;
        const shape = (id, y, h, fontSize) => ({
            id, role: id, x: width * .075, y: height * y, width: width * .85, height: height * h,
            fontSize, bold: id === -1, paragraphs: [{ text: '', saved: '', readOnly: false }],
        });
        return { shapes: [shape(-1, .1, .18, 40), shape(-2, .31, .55, 24)], hasUnsupportedContent: false };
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
        return wrapper;
    }

    function layout(element, shape) {
        const percent = value => String(100 * value) + '%';
        Object.assign(element.style, {
            left: percent(shape.x / deck.width), top: percent(shape.y / deck.height),
            width: percent(shape.width / deck.width), height: percent(shape.height / deck.height),
            fontSize: String(100 * shape.fontSize / deck.width) + 'cqw',
            fontWeight: shape.bold ? '700' : '400', color: shape.color ?? '',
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
        fields.clear();
        typing = null;
        if (slide) render(canvas, slide, false);
        else canvas.replaceChildren();
    }

    function validShape(shape) {
        return Number.isInteger(shape?.id) &&
            [shape.x, shape.y, shape.width, shape.height, shape.fontSize].every(Number.isFinite) &&
            Array.isArray(shape.paragraphs) && shape.paragraphs.every(paragraph =>
                typeof paragraph?.text === 'string' && typeof paragraph.readOnly === 'boolean');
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
        const shape = canvas.contains(active) ? previousSlide?.shapes.find(shape =>
            shape.paragraphs.some(paragraph => fields.get(paragraph) === active)) : undefined;
        const scroll = [rail, stage].map(element => [element, element.scrollLeft, element.scrollTop]);
        const paragraphIndex = shape?.paragraphs.findIndex(paragraph => fields.get(paragraph) === active);
        const selection = shape && [active.selectionStart, active.selectionEnd, active.selectionDirection];
        const fieldScroll = shape && { scrollLeft: active.scrollLeft, scrollTop: active.scrollTop };
        const box = shape && active.closest('.shape');
        const boxScroll = box && { scrollLeft: box.scrollLeft, scrollTop: box.scrollTop };

        deck = data.deck;
        useRevision(data);
        changed.clear();
        history.length = future.length = 0;
        failure = null;
        autosaved = false;
        document.body.style.setProperty('--ratio', deck.width / deck.height);
        rail.replaceChildren();
        deck.slides.forEach((slide, i) => {
            for (const shape of slide.shapes) {
                for (const paragraph of shape.paragraphs) paragraph.saved = paragraph.text;
            }
            addThumbnail(slide, i);
        });
        const nextIndex = refreshedIndex(previousSlide, previousIndex, deck.slides);
        selectSlide(nextIndex < 0 ? previousIndex : nextIndex, false);
        updateControls();
        byId('notice').hidden = true;

        if (shape) {
            const nextShape = refreshedShape(previousSlide, deck.slides[nextIndex], shape);
            const field = fields.get(nextShape?.paragraphs[paragraphIndex]);
            if (field) {
                field.focus({ preventScroll: true });
                field.setSelectionRange(...selection);
                Object.assign(field, fieldScroll);
                Object.assign(field.closest('.shape'), boxScroll);
            } else if (!canvas.hidden) canvas.focus({ preventScroll: true });
        } else if (thumbnail >= 0) {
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
                    if (changed.has(p)) changes.push({ slide, shape: shape.id, paragraph, text: p.text });
                });
            }
        });
        return changes;
    }

    function sameShape(local, remote) {
        return remote && local.id === remote.id && local.x === remote.x && local.y === remote.y &&
            local.width === remote.width && local.height === remote.height && local.fontSize === remote.fontSize &&
            local.bold === remote.bold && local.color === remote.color &&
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
                    const text = next.paragraphs[p].text;
                    if (text === paragraph.saved) continue;
                    if (localTarget) return false;
                    if (savedTextCounts.has(text)) hasPossibleMove = true;
                    updates.set(paragraph, text);
                }
                if (hasLocalTarget && hasPossibleMove) return false;
            }
        }

        // Drop history that could restore text from before the remote edit.
        for (const stack of [history, future]) {
            for (let i = stack.length - 1; i >= 0; i--) {
                if (updates.has(stack[i].paragraph)) stack.splice(i, 1);
            }
        }
        typing = null;
        for (const [paragraph, text] of updates) {
            paragraph.saved = text;
            setText(paragraph, text);
            const field = fields.get(paragraph);
            if (field) field.value = text;
        }
        if (presenting && updates.size) render(canvas, deck.slides[index], false);
        return true;
    }

    // The POST response is a fresh read of the saved package. Keep local paragraph
    // objects and focused fields alive so history, selection and later edits survive.
    function rebase(saved, changes) {
        const mismatch = () => Object.assign(new Error('The saved slide layout changed.'), { status: 409 });
        if (saved.slides.length !== savingCount) throw mismatch();
        const updates = [];
        for (const change of changes) {
            if (!change.shape) continue;
            const local = deck.slides[change.slide].shapes;
            const number = local.findIndex(s => s.id === change.shape);
            const shape = local[number];
            const shapes = saved.slides[change.slide].shapes;
            let result = shapes.find(s => s.id === change.shape);
            if (change.shape < 0) {
                // Both placeholders can have identical text. The title is above the body.
                const created = shapes.filter(s => s.id > 0 && !local.some(old => old.id === s.id));
                created.sort((a, b) => a.y - b.y);
                result = change.shape === -1 ? created[0] : created.at(-1);
            }
            if (result?.paragraphs[change.paragraph]?.text !== change.text) throw mismatch();
            updates.push({ shape, number, result, change });
        }
        for (const { shape, number, result, change } of updates) {
            Object.assign(shape, result, { paragraphs: shape.paragraphs });
            layout(rail.children[change.slide].querySelector('.slide').children[number], shape);
            if (change.slide === index) layout(canvas.children[number], shape);
            const paragraph = shape.paragraphs[change.paragraph];
            paragraph.saved = change.text;
            if (paragraph.text === change.text) changed.delete(paragraph);
            else changed.add(paragraph);
        }
        saved.slides.forEach(({ slideId }, i) => {
            if (slideId != null) deck.slides[i].slideId = slideId;
        });
        // The API can append but cannot delete a slide once committed.
        for (let i = history.length - 1; i >= 0; i--) {
            if (history[i].append && history[i].slide < savingCount) history.splice(i, 1);
        }
    }

    function postChanges(attempt, changes) {
        const body = JSON.stringify({ version, changes });
        if (changes.length > 1000 || new TextEncoder().encode(body).length > 2 * 1024 * 1024) {
            throw new Error('A save can include up to 1,000 changes and 2 MiB. Undo some edits and try again.');
        }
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
            else if (!presenting && (key === 'z' || key === 'y')) moveHistory(key === 'y' || event.shiftKey);
            else return;
        } else if (event.target instanceof HTMLTextAreaElement) {
            if (key === 'escape') canvas.focus();
            else if (key === 'enter') {
                const inputs = [...fields.values()];
                const next = inputs.indexOf(event.target) + (event.shiftKey ? -1 : 1);
                (inputs[next] ?? canvas).focus();
            } else return;
        } else if (event.target instanceof HTMLSelectElement) return;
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
