import { TextSelection } from '../word-engine.js';
import { byId, controls } from './controls.js';
import { blockText, headingLevel, headingText } from './document/blocks.js';
import { closeFind, showHeadings } from './document/search.js';
import { updateCommentButton } from './review/panel.js';
import { view } from './session.js';

const segmenter = typeof Intl.Segmenter === 'function' ? new Intl.Segmenter(undefined, { granularity: 'word' }) : null;
const wordCounts = new WeakMap();
export let headings = [];
let currentHeading;
export const protectedHeadings = new WeakMap();
export let documentDetails;

export function updateCurrentHeading(state, focusedHeading) {
    const { $head } = state.selection;
    const index = $head.index(0) - ($head.depth === 0 ? 1 : 0);
    const current = focusedHeading ? headings.find(heading => heading.key === focusedHeading.attrs.key)
        : headings.findLast(heading => heading.index <= index);
    if (current !== currentHeading) {
        currentHeading?.button.removeAttribute('aria-current');
        current?.button.setAttribute('aria-current', 'location');
        currentHeading = current;
    }
}

function words(block) {
    if (!wordCounts.has(block)) {
        const text = blockText(block);
        let count = 0;
        if (segmenter) {
            for (const segment of segmenter.segment(text)) if (segment.isWordLike) count++;
        } else {
            count = text.match(/[\p{L}\p{N}]+/gu)?.length ?? 0;
        }
        wordCounts.set(block, count);
    }
    return wordCounts.get(block);
}

function outlineHeading({ key, index, text, level, heading }) {
    if (!heading) {
        const item = document.createElement('li');
        const button = document.createElement('button');
        heading = { item, button };
        button.type = 'button';
        button.addEventListener('click', () => {
            const { doc } = view.state;
            const block = doc.maybeChild(heading.index);
            if (block?.attrs.key !== heading.key) return;
            const pos = doc.resolve(0).posAtIndex(heading.index);
            const target = view.nodeDOM(pos);
            if (!target) return;
            if (narrow) closeFind(false);
            if (block.isTextblock) {
                view.dispatch(view.state.tr.setSelection(TextSelection.create(doc, pos + 1)));
                if (!view.editable) view.dom.focus({ preventScroll: true });
                view.focus();
            } else {
                if (!target.hasAttribute('tabindex')) target.tabIndex = -1;
                target.focus({ preventScroll: true });
            }
            target.scrollIntoView?.({ block: 'start' });
        });
        item.append(button);
    }
    heading.key = key;
    heading.index = index;
    if (heading.item.dataset.level !== level) heading.item.dataset.level = level;
    if (heading.button.textContent !== text) heading.button.textContent = text;
    return heading;
}

function uniqueLabels(items, label) {
    const matches = new Map();
    for (const item of items) {
        const key = label(item);
        matches.set(key, matches.has(key) ? null : item);
    }
    return matches;
}

function collectDocumentDetails(doc) {
    let wordCount = 0;
    let hasParagraph = false;
    const previous = new Map(headings.map(heading => [heading.key, heading]));
    const rows = [];
    doc.forEach((block, _, index) => {
        wordCount += words(block);
        hasParagraph ||= block.isTextblock;
        const text = headingText(block);
        const { key } = block.attrs;
        if (text) rows.push({ key, index, text, level: String(headingLevel(block)), heading: previous.get(key) });
    });
    // A restore can regenerate every key. An unchanged outline also gives
    // duplicate headings an unambiguous position, unless a known key moved.
    const unchanged = rows.length === headings.length && rows.every(({ heading, level, text }, i) =>
        (!heading || heading === headings[i]) && headings[i].item.dataset.level === level &&
        headings[i].button.textContent === text);
    if (unchanged) {
        for (const [i, row] of rows.entries()) row.heading = headings[i];
    } else if (headings.length && rows.some(row => !row.heading)) {
        const claimed = new Set(rows.map(row => row.heading));
        const before = uniqueLabels(headings, h => h.item.dataset.level + ':' + h.button.textContent);
        const after = uniqueLabels(rows, row => row.level + ':' + row.text);
        for (const [label, row] of after) {
            const heading = before.get(label);
            if (row && !row.heading && heading && !claimed.has(heading)) row.heading = heading;
        }
    }
    const next = rows.map(outlineHeading);
    if (next.length !== headings.length || next.some((heading, index) => heading !== headings[index])) {
        const retained = new Set(next);
        for (const heading of headings) if (!retained.has(heading)) heading.item.remove();
        let current = controls.outlineItems.firstElementChild;
        for (const { item } of next) {
            if (current === item) current = current.nextElementSibling;
            else controls.outlineItems.insertBefore(item, current);
        }
    }
    headings = next;
    filterHeadings();
    return { doc, wordCount, hasParagraph };
}

export function updateDocumentDetails(previousDoc, edit) {
    const { doc } = view.state;
    if (edit && documentDetails?.doc === previousDoc) {
        const before = headingText(edit.before);
        const after = headingText(edit.after);
        if (Boolean(before) === Boolean(after)) {
            documentDetails.doc = doc;
            documentDetails.wordCount += words(edit.after) - words(edit.before);
            if (before !== after) {
                const heading = headings.find(heading => heading.index === edit.index);
                heading.button.textContent = after;
                if (controls.headingFilter.value) filterHeadings();
            }
        }
    }
    if (documentDetails?.doc !== doc) {
        documentDetails = collectDocumentDetails(doc);
    }
    const { wordCount, hasParagraph } = documentDetails;
    controls.outlineEmpty.hidden = headings.length > 0;
    const count = `${wordCount.toLocaleString()} ${wordCount === 1 ? 'word' : 'words'}`;
    if (controls.wordCount.value !== count) controls.wordCount.value = count;
    byId('suggest-help').hidden = !hasParagraph;
    updateCommentButton(hasParagraph);
}

function filterHeadings() {
    const query = controls.headingFilter.value.trim().toLocaleLowerCase();
    let matches = 0;
    for (const { button, item } of headings) {
        item.hidden = Boolean(query) && !button.textContent.toLocaleLowerCase().includes(query);
        if (!item.hidden) matches++;
    }
    byId('outline-no-results').hidden = !headings.length || matches > 0;
}

const main = controls.outline.closest('main');
let narrow = main.clientWidth <= 780;

export function bindOutline() {
    let desktopOpen = true;
    if (!narrow) showHeadings(false);
    controls.navigation.addEventListener('click', () => {
        if (controls.outline.hidden) showHeadings();
        else closeFind();
    });
    controls.headingFilter.addEventListener('input', filterHeadings);
    controls.headingFilter.addEventListener('keydown', event => {
        if (event.isComposing || event.key !== 'Enter') return;
        event.preventDefault();
        headings.find(heading => !heading.item.hidden)?.button.click();
    });
    // History can dock alongside the page without resizing the window.
    new ResizeObserver(() => {
        const compact = main.clientWidth <= 780;
        if (narrow === compact) return;
        narrow = compact;
        // A live search remains usable when rotating a phone or resizing the window.
        if (!controls.findPanel.hidden) return;
        if (narrow) {
            desktopOpen = !controls.outline.hidden;
            closeFind(controls.outline.contains(document.activeElement));
        } else if (desktopOpen) showHeadings(false);
    }).observe(main);
}
