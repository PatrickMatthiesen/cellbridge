import { canvas, stage } from './dom.js';
import { model, notesDrafts } from './state.js';

function element(parent, tag, id, label = '') {
    const node = parent.ownerDocument.createElement(tag);
    node.id = id;
    node.textContent = label;
    parent.append(node);
    return node;
}

function audienceWindow() {
    let popup, page;
    try {
        popup = window.open('', '_blank', 'popup,width=1120,height=700');
        if (!popup || popup.closed) return;
        page = popup.document;
        popup.opener = null;
        page.documentElement.lang = document.documentElement.lang;
        page.title = 'Slide show';
        // Use the host's versioned stylesheet URL. The new page only receives slide content.
        for (const source of document.querySelectorAll('link[rel="stylesheet"][href$="/slides.css"], link[rel="stylesheet"][href$="/editor.css"]')) {
            const style = page.createElement('link');
            style.rel = 'stylesheet';
            style.href = source.href;
            page.head.append(style);
        }
        page.body.className = 'audience';
        page.body.dataset.editorTheme = 'dark';
        const frame = element(page.body, 'div', 'audience-frame');
        const slide = element(frame, 'div', 'audience-slide');
        slide.className = 'slide';
        const fullscreen = element(page.body, 'button', 'audience-fullscreen', 'Full screen');
        fullscreen.hidden = !page.fullscreenEnabled;
        fullscreen.addEventListener('click', () => {
            page.documentElement.requestFullscreen().catch(() => { fullscreen.hidden = true; });
        });
        return { popup, page, slide };
    } catch {
        if (page) popup.close();
    }
}

function elapsedTime(milliseconds) {
    const seconds = Math.floor(milliseconds / 1000);
    return [Math.floor(seconds / 3600), Math.floor(seconds / 60) % 60, seconds % 60]
        .map(value => String(value).padStart(2, '0')).join(':');
}

export function openPresenter({ renderer, selectSlide, exitPresentation }) {
    const audience = audienceWindow();
    if (!audience) return;
    const { popup, page, slide } = audience;
    const workspace = stage.parentElement;
    document.body.classList.add('presenter');
    const header = element(workspace, 'div', 'presenter-header');
    element(header, 'span', 'presenter-live', 'Current slide');
    const elapsed = element(header, 'span', 'presenter-elapsed', 'Elapsed ');
    const timer = element(elapsed, 'span', 'presenter-timer', '00:00:00');
    timer.setAttribute('role', 'timer');

    const side = element(workspace, 'aside', 'presenter-side');
    const upcoming = element(side, 'section', 'presenter-upcoming');
    element(upcoming, 'h2', 'presenter-next-heading', 'Next slide');
    const frame = element(upcoming, 'div', 'presenter-frame');
    const preview = element(frame, 'div', 'presenter-next');
    preview.className = 'slide';
    preview.inert = true;
    const end = element(frame, 'p', 'presenter-end', 'End of presentation');
    const speaker = element(side, 'section', 'presenter-speaker');
    element(speaker, 'h2', 'presenter-notes-heading', 'Speaker notes');
    const notes = element(speaker, 'div', 'presenter-notes');
    notes.tabIndex = 0;
    notes.setAttribute('role', 'region');
    notes.setAttribute('aria-labelledby', 'presenter-notes-heading');
    notes.addEventListener('keydown', event => {
        if (['ArrowDown', 'ArrowUp', 'PageUp', 'PageDown', 'Home', 'End'].includes(event.key)) event.stopPropagation();
    });

    function connected() {
        // A navigated popup can be cross-origin, or expose a different same-origin document.
        try { return !popup.closed && popup.document === page; }
        catch { return false; }
    }

    let version, previous;
    function sync() {
        const current = model.deck.slides[model.index];
        if (!current || !connected()) return exitPresentation();
        version = model.version;
        page.body.style.setProperty('--ratio', model.deck.width / model.deck.height);
        slide.setAttribute('aria-label', 'Slide ' + (model.index + 1));
        // Use presentation rendering for both views. Miniatures register editable thumbnail bindings.
        renderer.render(slide, current, false);
        const next = model.deck.slides[model.index + 1];
        preview.hidden = !next;
        end.hidden = Boolean(next);
        if (next) renderer.render(preview, next, false);
        else preview.replaceChildren();
        const text = notesDrafts.get(current.slideId)?.text ?? current.notes?.text;
        const message = text || 'No speaker notes';
        if (notes.textContent !== message) notes.textContent = message;
        notes.toggleAttribute('data-empty', !text);
        if (previous !== current) notes.scrollTop = 0;
        previous = current;
    }

    function audienceKey(event) {
        if (event.isComposing || event.altKey || event.ctrlKey || event.metaKey || event.defaultPrevented) return;
        const key = event.key;
        if (key === 'Escape') exitPresentation();
        else if (key === 'Home') selectSlide(0);
        else if (key === 'End') selectSlide(model.deck.slides.length - 1);
        else if (['ArrowLeft', 'ArrowUp', 'PageUp'].includes(key)) selectSlide(model.index - 1);
        else if (['ArrowRight', 'ArrowDown', 'PageDown'].includes(key) ||
            key === ' ' && event.target.tagName !== 'BUTTON') selectSlide(model.index + 1);
        else return;
        event.preventDefault();
    }

    function fullscreenChanged() {
        if (!page.fullscreenElement) exitPresentation();
    }

    const started = performance.now();
    const interval = setInterval(() => {
        if (!connected()) return exitPresentation();
        // A background save can merge new text without navigating.
        if (version !== model.version) sync();
        timer.textContent = elapsedTime(performance.now() - started);
    }, 1000);
    canvas.addEventListener('slidechange', sync);
    page.addEventListener('keydown', audienceKey);
    page.addEventListener('fullscreenchange', fullscreenChanged);
    window.addEventListener('pagehide', exitPresentation);

    function close() {
        clearInterval(interval);
        canvas.removeEventListener('slidechange', sync);
        page.removeEventListener('keydown', audienceKey);
        page.removeEventListener('fullscreenchange', fullscreenChanged);
        window.removeEventListener('pagehide', exitPresentation);
        header.remove();
        side.remove();
        document.body.classList.remove('presenter');
        if (connected()) popup.close();
    }

    return { close };
}
