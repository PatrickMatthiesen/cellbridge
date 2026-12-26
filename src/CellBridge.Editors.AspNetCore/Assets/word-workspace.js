import { bindZoom } from './editor-zoom.js';

const focusButton = document.getElementById('focus-mode');
const exitFocus = document.getElementById('word-exit-focus');
const zoom = document.getElementById('zoom');
const printButton = document.getElementById('print');
const pdfButton = document.getElementById('word-export-pdf');
const editor = document.getElementById('editor');
const findPanel = document.getElementById('find-panel');
const navigation = document.getElementById('outline');
const chrome = document.getElementById('editor-chrome');
const workspace = document.getElementById('workspace');
const column = editor.parentElement;
const review = document.getElementById('review-panel');
const statusBar = document.getElementById('word-status-bar');
const pageNav = document.getElementById('browser-page-nav');
const pageNumber = document.getElementById('browser-page');
const pageCount = document.getElementById('browser-page-count');
const goToPage = pageNav.querySelector('button');
const print = window.matchMedia('print');
const rootStyle = document.documentElement.style;

let refreshFrame;
let editingPageNumber = false;
let jumpedPage;
let zoomAnchor;

function pages() {
    const layer = editor.lastElementChild;
    if (!workspace.hidden && layer?.classList.contains('word-pages')) return layer.children;
}

function viewportTop() {
    const top = Math.max(0, chrome.getBoundingClientRect().bottom);
    return (!navigation.hidden && getComputedStyle(navigation).position === 'fixed'
        ? Math.max(top, navigation.getBoundingClientRect().bottom) : top) + 8;
}

function viewportBottom() {
    const bottom = document.documentElement.clientHeight - statusBar.offsetHeight;
    return !review.hidden && getComputedStyle(review).position === 'fixed'
        ? Math.min(bottom, review.getBoundingClientRect().top)
        : bottom;
}

function currentPage(frames, top) {
    if (jumpedPage && jumpedPage.scrollY !== window.scrollY) jumpedPage = null;
    if (jumpedPage && frames[jumpedPage.index]) {
        const bounds = frames[jumpedPage.index].getBoundingClientRect();
        if (bounds.bottom > top && bounds.top < viewportBottom()) return jumpedPage.index;
    }

    // The page frames are in order. Find the first one below the sticky toolbar.
    let first = 0;
    let last = frames.length - 1;
    while (first < last) {
        const middle = Math.floor((first + last) / 2);
        if (frames[middle].getBoundingClientRect().bottom > top) last = middle;
        else first = middle + 1;
    }
    return first;
}

function showPageNumber() {
    const frames = pages();
    const total = frames?.length ?? 0;
    const disabled = total < 2;
    if (disabled && pageNav.contains(document.activeElement)) zoom.focus({ preventScroll: true });
    pageNumber.disabled = goToPage.disabled = disabled;
    const count = total ? String(total) : '–';
    if (pageCount.textContent !== count) pageCount.textContent = count;
    if (editingPageNumber && !disabled) return;
    const current = total ? String(currentPage(frames, viewportTop()) + 1) : '';
    if (pageNumber.value !== current) pageNumber.value = current;
}

function setZoom(value) {
    if (rootStyle.getPropertyValue('--zoom') === value) return false;
    rootStyle.setProperty('--zoom', value);
    return true;
}

function fitWidth() {
    // setPageSize writes the paper width in points. The column has an independent width in this mode.
    const paperWidth = parseFloat(rootStyle.getPropertyValue('--page-width')) * 96 / 72 || 816;
    if (!column.clientWidth || paperWidth <= 0) return false;
    return setZoom(String(Math.min(1, column.clientWidth / paperWidth)));
}

function selectionRect(range) {
    if (!range || !editor.contains(range.startContainer)) return;
    return range.getClientRects()[0];
}

function captureZoomAnchor() {
    const frames = pages();
    if (!frames?.length) return;
    const top = viewportTop();
    const index = currentPage(frames, top);
    const bounds = frames[index].getBoundingClientRect();
    const selection = document.getSelection();
    let range;
    let selectionTop;
    if (editor.contains(selection?.focusNode)) {
        range = document.createRange();
        range.setStart(selection.focusNode, selection.focusOffset);
        range.collapse(true);
        const rect = selectionRect(range);
        if (rect && rect.top >= top && rect.bottom <= viewportBottom()) selectionTop = rect.top;
    }
    return {
        index, fraction: Math.min(1, Math.max(0, (top - bounds.top) / (bounds.height || 1))),
        offset: Math.max(0, bounds.top - top), range, selectionTop,
        scrollY: window.scrollY, focus: document.activeElement,
    };
}

function restoreZoomAnchor(anchor) {
    const scroller = document.scrollingElement;
    const bottom = scroller.scrollHeight - scroller.clientHeight;
    if (Math.abs(window.scrollY - Math.min(anchor.scrollY, bottom)) > 1 ||
        document.activeElement !== anchor.focus) return;
    const frames = pages();
    if (!frames?.length) return;
    const rect = anchor.selectionTop === undefined ? null : selectionRect(anchor.range);
    const index = Math.min(anchor.index, frames.length - 1);
    const bounds = frames[index].getBoundingClientRect();
    const delta = rect ? rect.top - anchor.selectionTop
        : bounds.top + anchor.fraction * bounds.height - viewportTop() - anchor.offset;
    if (Math.abs(delta) >= 1) window.scrollBy({ top: delta, behavior: 'instant' });
    if (!rect) jumpedPage = { index, scrollY: window.scrollY };
}

function scheduleRefresh() {
    if (refreshFrame != null) return;
    refreshFrame = requestAnimationFrame(() => {
        refreshFrame = null;
        if (print.matches) return;
        for (const control of [focusButton, printButton, pdfButton, zoom]) {
            if (control.disabled !== workspace.hidden) control.disabled = workspace.hidden;
        }
        if (zoom.value === 'fit-width') fitWidth();
        syncZoom();
        showPageNumber();
    });
}

const sizes = new ResizeObserver(scheduleRefresh);
for (const element of [column, chrome, review, statusBar, document.getElementById('outline')]) sizes.observe(element);
window.addEventListener('resize', scheduleRefresh);
window.addEventListener('scroll', scheduleRefresh, { passive: true });
print.addEventListener('change', scheduleRefresh);
editor.addEventListener('word-pagination', () => {
    if (zoomAnchor) {
        restoreZoomAnchor(zoomAnchor);
        zoomAnchor = null;
    }
    scheduleRefresh();
});

pageNumber.addEventListener('input', () => {
    editingPageNumber = true;
    pageNumber.setCustomValidity('');
});
pageNumber.addEventListener('blur', () => {
    editingPageNumber = false;
    pageNumber.setCustomValidity('');
    scheduleRefresh();
});
pageNav.addEventListener('submit', event => {
    event.preventDefault();
    const frames = pages();
    if (!frames || frames.length < 2) return;
    const value = pageNumber.value.trim();
    const index = Number(value) - 1;
    if (!/^\d+$/.test(value) || index < 0 || index >= frames.length) {
        pageNumber.setCustomValidity(`Enter a browser page from 1 to ${frames.length}.`);
        pageNumber.reportValidity();
        return;
    }
    editingPageNumber = false;
    zoomAnchor = null;
    pageNumber.setCustomValidity('');
    window.scrollBy({ top: frames[index].getBoundingClientRect().top - viewportTop(), behavior: 'instant' });
    jumpedPage = { index, scrollY: window.scrollY };
    showPageNumber();
});

function setFocusMode(enabled) {
    if (enabled && !findPanel.hidden) document.getElementById('find-close').click();
    document.body.classList.toggle('focused', enabled);
    exitFocus.hidden = !enabled;
    focusButton.setAttribute('aria-pressed', String(enabled));
    const name = enabled ? 'Exit focus mode' : 'Focus mode';
    focusButton.setAttribute('aria-label', name);
    focusButton.title = enabled ? `${name} (Escape)` : name;
}

function toggleFocus() {
    setFocusMode(!document.body.classList.contains('focused'));
    editor.querySelector('.ProseMirror')?.focus({ preventScroll: true });
}
focusButton.addEventListener('click', toggleFocus);
exitFocus.addEventListener('click', toggleFocus);

// Restore the tools before the toolbar handles Alt+F10 at document capture.
window.addEventListener('keydown', event => {
    if (event.isComposing || !document.body.classList.contains('focused')) return;
    if (event.altKey && event.key === 'F10' && editor.contains(event.target)) {
        setFocusMode(false);
    } else if (event.key === 'Escape' && findPanel.hidden) {
        setFocusMode(false);
    }
}, true);

const syncZoom = bindZoom(zoom, () => {
    const anchor = captureZoomAnchor();
    const fit = zoom.value === 'fit-width';
    workspace.toggleAttribute('data-fit-width', fit);
    zoomAnchor = (fit ? fitWidth() : setZoom(zoom.value)) ? anchor : null;
}, () => Number(rootStyle.getPropertyValue('--zoom')) || 1);
printButton.addEventListener('click', () => window.print());
pdfButton.addEventListener('click', () => printButton.click());
scheduleRefresh();
