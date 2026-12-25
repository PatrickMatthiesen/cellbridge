import { TextSelection } from '../word-engine.js';
import { byId, controls } from './controls.js';
import { blockText, headingLevel, headingText } from './document/blocks.js';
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

function outlineHeading(block, index, text, previous) {
    const { key } = block.attrs;
    let heading = previous.get(key);
    if (!heading) {
        const item = document.createElement('li');
        const button = document.createElement('button');
        heading = { key, item, button };
        button.type = 'button';
        button.addEventListener('click', () => {
            const { doc } = view.state;
            const block = doc.maybeChild(heading.index);
            if (block?.attrs.key !== key) return;
            const pos = doc.resolve(0).posAtIndex(heading.index);
            const target = view.nodeDOM(pos);
            if (!target) return;
            if (phoneHeader.matches) controls.outline.open = false;
            if (block.isTextblock) {
                view.dispatch(view.state.tr.setSelection(TextSelection.create(doc, pos + 1)));
                if (!view.editable) view.dom.focus({ preventScroll: true });
                view.focus();
            } else {
                if (!target.hasAttribute('tabindex')) target.tabIndex = -1;
                target.focus({ preventScroll: true });
            }
            target.scrollIntoView({ block: 'start' });
        });
        item.append(button);
    }
    heading.index = index;
    heading.item.dataset.level = headingLevel(block);
    if (heading.button.textContent !== text) heading.button.textContent = text;
    return heading;
}

function collectDocumentDetails(doc) {
    let wordCount = 0;
    let hasParagraph = false;
    const previous = new Map(headings.map(heading => [heading.key, heading]));
    const next = [];
    doc.forEach((block, _, index) => {
        wordCount += words(block);
        hasParagraph ||= block.isTextblock;
        const text = headingText(block);
        if (text) next.push(outlineHeading(block, index, text, previous));
    });
    if (next.length !== headings.length || next.some((heading, index) => heading !== headings[index])) {
        const items = document.createDocumentFragment();
        for (const heading of next) items.append(heading.item);
        controls.outlineItems.replaceChildren(items);
    }
    headings = next;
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

const phoneHeader = window.matchMedia('(max-width: 780px)');
const outlineSummary = controls.outline.querySelector('summary');
const outlineHome = document.createComment('');
let desktopOutlineOpen;

function layoutWordHeader() {
    const focused = document.activeElement;
    const outlineFocused = controls.outline.contains(focused);
    if (phoneHeader.matches) {
        desktopOutlineOpen = controls.outline.open;
        controls.outline.open = false;
        byId('word-outline-slot').append(controls.outline);
    } else if (desktopOutlineOpen !== undefined) {
        outlineHome.after(controls.outline);
        controls.outline.open = desktopOutlineOpen;
    }

    if (outlineFocused) (controls.outline.open ? focused : outlineSummary).focus({ preventScroll: true });
}

function dismissPhoneOutline(event) {
    if (phoneHeader.matches && controls.outline.open && !controls.outline.contains(event.target)) {
        if (controls.outline.contains(document.activeElement)) outlineSummary.focus({ preventScroll: true });
        controls.outline.open = false;
    }
}

export function bindOutline() {
    controls.outline.before(outlineHome);
    controls.outline.addEventListener('keydown', event => {
        if (!phoneHeader.matches || !controls.outline.open || event.key !== 'Escape' || event.isComposing) return;
        event.preventDefault();
        event.stopPropagation();
        controls.outline.open = false;
        outlineSummary.focus({ preventScroll: true });
    });
    document.addEventListener('focusin', dismissPhoneOutline);
    document.addEventListener('pointerdown', dismissPhoneOutline);
    phoneHeader.addEventListener('change', layoutWordHeader);
    layoutWordHeader();
}
