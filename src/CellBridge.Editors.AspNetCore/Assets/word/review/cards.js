import { editing, reviewNavigationBusy, writeBlocked } from '../access.js';
import { byId, chrome, element, review, statusBar } from '../controls.js';
import { keyForSource, model, reviewBlock } from '../document/sources.js';
import { view } from '../session.js';
import { reviewDate, reviewName, reviewTitle } from './labels.js';
import { focusReviewForm, panelDraft, showPanel, updateReviewPanel } from './panel.js';

let reviewFilter = 'changes';
export let reviewLists = { changes: [], open: [], all: [] };
let reviewRepliesByThread = new Map();
let reviewThreadByReply = new Map();
let reviewCardEntries = new Map();
export let reviewCards = new Map();
export let currentReviewItem;

function reviewThread(item) {
    return reviewThreadByReply.get(item) ?? item;
}

export function updateReviewNavigation() {
    const items = reviewLists[reviewFilter];
    const index = items.indexOf(reviewThread(currentReviewItem));
    const position = index >= 0 ? `${index + 1} of ${items.length}` : '';
    review.position.hidden = !position;
    if (review.position.textContent !== position) review.position.textContent = position;
    review.filter.disabled = reviewNavigationBusy();
    const disabled = !items.length || review.filter.disabled;
    review.previous.setAttribute('aria-disabled', String(disabled || index === 0));
    review.next.setAttribute('aria-disabled', String(disabled || index === items.length - 1));
    const changes = reviewLists.changes;
    const selected = changes.indexOf(currentReviewItem);
    const unavailable = !changes.length || review.filter.disabled;
    review.previousChange.disabled = unavailable || selected === 0;
    review.nextChange.disabled = unavailable || selected === changes.length - 1;
    review.accept.disabled = review.reject.disabled = unavailable || selected < 0 ||
        currentReviewItem.canReview === false || !editing.canReview || editing.mode === 'viewing' || writeBlocked();
}

function selectReviewItem(item, previous = reviewCards.get(currentReviewItem)) {
    currentReviewItem = item;
    const card = reviewCards.get(item);
    if (previous !== card) {
        previous?.classList.remove('current');
        previous?.removeAttribute('aria-current');
        card?.classList.add('current');
        card?.setAttribute('aria-current', 'true');
    }
    updateReviewNavigation();
    return card;
}

export function showReviewLocation(item, focus = false) {
    const anchor = reviewThread(item);
    const target = reviewBlock(keyForSource(anchor.source));
    if (!target) return;
    const doc = view.state.doc;
    const block = view.nodeDOM(target.pos);
    const location = block => [...block.querySelectorAll('[data-revision-id], [data-comment-id]')].find(node =>
        anchor.kind ? node.dataset.revisionId === anchor.id : node.dataset.commentId === anchor.id) ?? block;
    function reveal() {
        const top = Math.max(0, chrome.getBoundingClientRect().bottom) + 8;
        let bottom = document.documentElement.clientHeight - statusBar.offsetHeight;
        if (!review.panel.hidden && getComputedStyle(review.panel).position === 'fixed') {
            bottom = Math.min(bottom, review.panel.getBoundingClientRect().top);
        }
        bottom -= 8;
        if (top >= bottom) return;
        const rect = location(view.nodeDOM(target.pos)).getBoundingClientRect();
        if (rect.top >= top && rect.bottom <= bottom) return;
        window.scrollBy(0, rect.top - top - Math.max(0, (bottom - top - rect.height) / 2));
    }
    location(block).scrollIntoView?.({ block: 'center', inline: 'nearest' });
    if (focus) block.focus({ preventScroll: true });
    reveal();
    if (!window.requestAnimationFrame) return;

    // Pagination runs in an animation frame and can schedule another pass if the editor width changes.
    const interaction = new AbortController();
    const stop = () => interaction.abort();
    for (const event of ['focusin', 'pointerdown', 'wheel', 'keydown']) {
        document.addEventListener(event, stop, { capture: true, signal: interaction.signal });
    }
    window.addEventListener('blur', stop, { signal: interaction.signal });
    function afterLayout() {
        if (interaction.signal.aborted || currentReviewItem !== item || review.panel.hidden || view.state.doc !== doc) {
            stop();
            return false;
        }
        reveal();
        return true;
    }
    requestAnimationFrame(() => {
        if (!afterLayout()) return;
        requestAnimationFrame(() => {
            afterLayout();
            stop();
        });
    });
}

export function openReviewItem(item) {
    if (reviewNavigationBusy()) {
        if (panelDraft() && !editing.reviewing) focusReviewForm();
        return;
    }
    showPanel(true);
    const filter = filterForReviewItem(item);
    if (filter !== reviewFilter) renderReviewFilter(filter, item);
    else selectReviewItem(item);
    const card = reviewCards.get(item);
    card?.focus({ preventScroll: true });
    card?.scrollIntoView?.({ block: 'nearest' });
}

function navigateReview(direction, button) {
    if (button.getAttribute('aria-disabled') === 'true') return;
    const items = reviewLists[reviewFilter];
    const current = items.indexOf(reviewThread(currentReviewItem));
    const index = current < 0 ? (direction > 0 ? 0 : items.length - 1) : current + direction;
    const item = items[index];
    selectReviewItem(item).scrollIntoView?.({ block: 'nearest' });
    showReviewLocation(item);
}

function navigateChange(direction) {
    if (reviewNavigationBusy()) return;
    const changes = reviewLists.changes;
    const current = changes.indexOf(currentReviewItem);
    const item = changes[current < 0 ? (direction > 0 ? 0 : changes.length - 1) : current + direction];
    if (!item) return;
    openReviewItem(item);
    showReviewLocation(item);
}

let runReviewAction;

function reviewCard(entry) {
    const { item, writable } = entry;
    const card = element('article', '', 'review-card');
    card.tabIndex = -1;
    card.dataset.source = item.source;
    card.dataset[item.kind ? 'revisionId' : 'commentId'] = item.id;
    card.dataset.kind = item.kind ?? (item.parentId != null ? 'reply' : 'comment');
    card.setAttribute('aria-label', reviewTitle(item));
    const jump = element('button', reviewName(item), 'review-jump');
    jump.title = 'Show in document';
    jump.addEventListener('click', () => {
        const target = entry.item;
        if (reviewCards.get(target) !== card || reviewNavigationBusy()) return;
        selectReviewItem(target);
        showReviewLocation(target, true);
    });
    const author = element('div', item.author || 'Unknown author', 'review-author');
    if (item.date) author.append(element('time', reviewDate(item)));
    const heading = element('div', '', 'review-item-heading');
    heading.append(jump, author);
    card.append(heading);
    if (item.kind === 'paragraphInsert' || item.kind === 'paragraphDelete') {
        card.append(element('p', item.kind === 'paragraphInsert'
            ? 'Accept to keep the break. Reject to join the paragraphs.'
            : 'Accept to join the paragraphs. Reject to keep the break.'));
    } else card.append(element('p', item.text));
    if (item.canReview === false) {
        card.append(element('p', 'Open this document in Word to review this item.', 'review-hint'));
    } else if (writable) {
        const actions = element('div', '', 'review-actions');
        function action(kind, label) {
            const button = element('button', label);
            button.dataset.reviewAction = kind;
            button.addEventListener('click', () => {
                if (reviewCards.get(entry.item) === card) runReviewAction(entry.item, kind, button);
            });
            actions.append(button);
        }
        if (item.kind) {
            action('accept', 'Accept');
            action('reject', 'Reject');
            if (item.kind === 'insert') action('editInsertion', 'Edit insertion');
        } else {
            if (item.parentId == null) {
                if (!item.resolved) action('reply', 'Reply');
                action(item.resolved ? 'reopen' : 'resolve', item.resolved ? 'Reopen' : 'Resolve');
            }
            action('deleteComment', item.parentId == null ? 'Delete thread' : 'Delete reply');
        }
        card.append(actions);
    }
    return card;
}

function filterForReviewItem(item) {
    if (item.kind) return 'changes';
    return reviewFilter === 'all' || reviewThread(item).resolved ? 'all' : 'open';
}

function revisionAfterDecision({ source, start, preceding }) {
    // A decision can join this paragraph to the following one. The resolved position
    // still marks the boundary between the revisions before and after the decision.
    let remaining = preceding;
    const next = reviewLists.changes.find(item => {
        if (item.source !== source) return item.source > source;
        if (item.start !== start) return item.start > start;
        return remaining-- === 0;
    });
    return next ?? reviewLists.changes.at(-1);
}

export function reviewDecisionPosition(source, id) {
    const reviewRevisions = reviewLists.changes;
    const index = reviewRevisions.findIndex(item => item.source === source && item.id === id);
    const target = reviewRevisions[index];
    if (!target) return;
    let preceding = 0;
    for (let i = index - 1; i >= 0; i--) {
        const item = reviewRevisions[i];
        if (item.source !== source || item.start !== target.start) break;
        preceding++;
    }
    return { source, start: target.start, preceding };
}

function findReviewItem(items, previous) {
    if (!previous) return;
    const matches = items.filter(item => item.id === previous.id && item.kind === previous.kind);
    return matches.find(item => item.source === previous.source) ?? (matches.length === 1 ? matches[0] : undefined);
}

export function renderReviews({ decision, newComment } = {}) {
    const focused = document.activeElement;
    const focusedCard = focused?.closest('.review-card');
    const focusedItem = focusedCard && [...reviewCards].find(([, card]) => card === focusedCard)?.[0];
    const lastThread = reviewThread(currentReviewItem);
    const lastIndex = reviewLists[reviewFilter].indexOf(lastThread);
    const items = [...model.reviewsBySource.values()].flat().sort((a, b) => a.source - b.source || a.start - b.start);
    const comments = items.filter(item => !item.kind);
    const commentIds = new Set(comments.map(item => item.id));
    const replies = new Map();
    const threads = [];
    for (const item of comments) {
        if (!commentIds.has(item.parentId)) {
            threads.push(item);
            continue;
        }
        if (!replies.has(item.parentId)) replies.set(item.parentId, []);
        replies.get(item.parentId).push(item);
    }
    reviewRepliesByThread = new Map();
    reviewThreadByReply = new Map();
    for (const thread of threads) {
        const members = [...(replies.get(thread.id) ?? [])];
        for (const reply of members) {
            reviewThreadByReply.set(reply, thread);
            members.push(...(replies.get(reply.id) ?? []));
        }
        reviewRepliesByThread.set(thread, members);
    }

    reviewLists = {
        changes: items.filter(item => item.kind),
        open: threads.filter(item => !item.resolved),
        all: threads,
    };
    const count = reviewLists.changes.length + threads.length;
    const countLabel = count ? String(count) : '';
    if (review.count.textContent !== countLabel) review.count.textContent = countLabel;
    review.navigation.hidden = !count;
    updateReviewPanel();
    const labels = { changes: 'Changes', open: 'Open comments', all: 'All comments' };
    for (const option of review.filter.options) {
        const total = reviewLists[option.value].length;
        const label = `${labels[option.value]} (${total})`;
        if (option.textContent !== label) option.textContent = label;
        option.disabled = !total;
    }

    let filter = newComment ? filterForReviewItem(newComment) : reviewFilter;
    if (!reviewLists[filter].length) {
        if (filter === 'open' && threads.length) filter = 'all';
        else if (reviewLists.changes.length) filter = 'changes';
        else if (reviewLists.open.length) filter = 'open';
        else filter = threads.length ? 'all' : 'changes';
    }
    let selected = newComment ?? (decision ? revisionAfterDecision(decision)
        : findReviewItem(items, currentReviewItem) ?? findReviewItem(items, lastThread));
    if ((!selected || !reviewLists[filter].includes(reviewThread(selected))) && lastIndex >= 0) {
        selected = reviewLists[filter][Math.min(lastIndex, reviewLists[filter].length - 1)];
    }
    renderReviewFilter(filter, selected);

    if (!editing.reviewing && !review.panel.hidden && (focusedItem || !count && review.navigation.contains(focused))) {
        const card = reviewCards.get(findReviewItem(items, focusedItem));
        const replacement = focused.dataset.reviewAction
            ? card?.querySelector(`[data-review-action="${focused.dataset.reviewAction}"]:enabled`)
            : focused.classList.contains('review-jump') ? card?.querySelector('.review-jump:enabled') : card;
        const target = replacement ?? card ?? reviewCards.get(currentReviewItem) ?? byId('review-heading');
        if (target !== document.activeElement) target.focus({ preventScroll: true });
    }
}

const reviewCardFields = ['text', 'author', 'date', 'canReview', 'parentId', 'resolved', 'start', 'length'];
const reviewAnchorFields = ['id', 'source', 'start', 'length'];

function renderReviewFilter(filter, selected) {
    reviewFilter = filter;
    review.filter.value = filter;
    const unit = filter === 'changes' ? 'change' : 'thread';
    for (const [button, label] of [[review.previous, 'Previous ' + unit], [review.next, 'Next ' + unit]]) {
        button.setAttribute('aria-label', label);
        button.title = label;
    }
    const previousCards = reviewCards;
    const entries = new Map();
    reviewCards = new Map();
    function append(item) {
        const key = JSON.stringify([item.source, item.kind, item.id]);
        const anchor = reviewThread(item);
        const writable = editing.canReview && editing.mode !== 'viewing' && item.canReview !== false;
        let entry = reviewCardEntries.get(key);
        if (entry && entry.writable === writable && reviewCardFields.every(field => entry.item[field] === item[field]) &&
            reviewAnchorFields.every(field => entry.anchor[field] === anchor[field])) {
            // Navigation and actions use the current revision's item even when the card stays in place.
            entry.item = item;
            entry.anchor = anchor;
        } else {
            entry = { item, anchor, writable };
            entry.card = reviewCard(entry);
        }
        entries.set(key, entry);
        reviewCards.set(item, entry.card);
    }
    for (const item of reviewLists[filter]) {
        const replies = reviewRepliesByThread.get(item) ?? [];
        append(item);
        replies.forEach(reply => append(reply));
    }
    reviewCardEntries = entries;

    const cards = new Set(reviewCards.values());
    for (const card of previousCards.values()) if (!cards.has(card)) card.remove();
    let child = review.items.firstChild;
    for (const card of cards) {
        if (card === child) child = child.nextSibling;
        else review.items.insertBefore(card, child);
    }
    selectReviewItem(reviewCards.has(selected) ? selected : undefined, previousCards.get(currentReviewItem));
    updateReviewCardControls();
}

export function updateReviewCardControls() {
    const busy = reviewNavigationBusy();
    for (const button of review.items.querySelectorAll('.review-jump')) button.disabled = busy;
    for (const button of review.items.querySelectorAll('[data-review-action]')) button.disabled = busy || writeBlocked();
}

export function bindReviewNavigation({ beginDraft, submitReview }) {
    runReviewAction = (item, kind, button) => {
        if (button.disabled) return;
        const key = keyForSource(item.source);
        const change = { kind, id: item.id };
        selectReviewItem(item);
        if (kind === 'editInsertion' || kind === 'reply') beginDraft(key, change, item);
        else void submitReview(key, change, button);
    };
    review.filter.addEventListener('change', () => {
        const filter = review.filter.value;
        if (review.filter.disabled || !reviewLists[filter]?.length) {
            review.filter.value = reviewFilter;
            return;
        }
        if (filter === reviewFilter) return;
        renderReviewFilter(filter, currentReviewItem);
        const card = reviewCards.get(currentReviewItem);
        if (card) card.scrollIntoView?.({ block: 'nearest' });
        else byId('review-content').scrollTop = 0;
    });
    review.previous.addEventListener('click', () => navigateReview(-1, review.previous));
    review.next.addEventListener('click', () => navigateReview(1, review.next));
    review.previousChange.addEventListener('click', () => navigateChange(-1));
    review.nextChange.addEventListener('click', () => navigateChange(1));
    for (const kind of ['accept', 'reject']) {
        review[kind].addEventListener('click', () => {
            if (review[kind].disabled || !currentReviewItem?.kind || reviewNavigationBusy()) return;
            showPanel(true);
            reviewCards.get(currentReviewItem)?.querySelector('[data-review-action="' + kind + '"]:enabled')?.click();
        });
    }
}
