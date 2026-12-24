import { byId, canvas, findBar, findButton, findLines, findText } from './dom.js';
import { model, saveState } from './state.js';

export function createFinder({ selectSlide }) {
    const findResult = byId('find-result');
    const findPrevious = byId('find-previous');
    const findNext = byId('find-next');

    let findMatches = [];
    let findNumber = 0;
    let findHighlight;
    let focusBeforeFind;

    function currentFindMatch() {
        return findMatches.find(match => findNumber > match.start && findNumber <= match.end);
    }

    function showFindMatch(reveal = false) {
        findHighlight?.removeAttribute('data-find-match');
        const match = currentFindMatch();
        findHighlight = match?.slide === model.index ? findLines.get(match.paragraph) : undefined;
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
            for (const [slide, { shapes }] of model.deck.slides.entries()) {
                for (const shape of shapes) {
                    const { paragraphs, drawing } = shape;
                    const content = drawing?.image != null && drawing.altText ? [...paragraphs, shape] : paragraphs;
                    for (const paragraph of content) {
                        const start = count;
                        while (pattern.test(paragraph === shape ? drawing.altText : paragraph.text)) count++;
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
        if (saveState.authoring) return;
        const count = findMatches.at(-1)?.end ?? 0;
        if (count) {
            if (currentFindMatch()?.slide === model.index) {
                findNumber = (findNumber - 1 + direction + count) % count + 1;
            } else if (direction > 0) {
                const match = findMatches.find(match => match.slide >= model.index) ?? findMatches[0];
                findNumber = match.start + 1;
            } else {
                const match = findMatches.findLast(match => match.slide <= model.index) ?? findMatches.at(-1);
                findNumber = match.end;
            }
            const match = currentFindMatch();
            if (match.slide !== model.index) selectSlide(match.slide);
        }
        showFindMatch(true);
    }

    function openFind() {
        if (!model.deck || model.presenting || saveState.authoring) return;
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

    findButton.addEventListener('click', openFind);
    findText.addEventListener('input', event => { if (!event.isComposing) refreshFind(true); });
    findText.addEventListener('compositionend', () => refreshFind(true));
    findPrevious.addEventListener('click', () => moveFind(-1));
    findNext.addEventListener('click', () => moveFind(1));
    byId('find-close').addEventListener('click', () => closeFind());

    return { showFindMatch, refreshFind, moveFind, openFind, closeFind };
}
