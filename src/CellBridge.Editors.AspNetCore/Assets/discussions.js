import {
    applyDiscussionView, discussionAccessLost, newDiscussionAvailable, requestDiscussion, sameOriginDiscussionUrl,
} from './discussions-state.js';

const textLimit = 2000;
const mentionLimit = 8;
const idPattern = /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i;
const dateFormat = new Intl.DateTimeFormat(undefined, { dateStyle: 'medium', timeStyle: 'short' });

function suggestionState(suggestion) {
    const outcome = { accepted: 'Accepted', dismissed: 'Dismissed', pending: 'Pending' }[suggestion.state];
    return suggestion.obsolete ? `Obsolete · ${outcome}` : outcome;
}

function element(tag, text, properties) {
    const node = Object.assign(document.createElement(tag), properties);
    if (text) node.textContent = text;
    return node;
}

function button(text, action, focusKey = text) {
    const node = element('button', text, { type: 'button' });
    node.dataset.discussionFocus = focusKey;
    node.addEventListener('click', action);
    return node;
}

function labelled(text, field) {
    const label = element('label', text);
    label.append(field);
    return label;
}

function revisionLink(revision) {
    const url = new URL(location.href);
    url.searchParams.delete('discussion');
    url.searchParams.delete('review');
    url.searchParams.set('revision', revision);
    return element('a', `Open revision ${revision}`, {
        href: url.pathname + url.search, target: '_blank', rel: 'noopener',
    });
}

export function mountDiscussions({
    snapshot, readSelection, jumpTo, toolbar = document.querySelector('.masthead'),
    reviewEnabled = true, openSavedLocation, onReadAccessLost,
}) {
    const url = sameOriginDiscussionUrl(document.body.dataset.discussionUrl, location.href);
    if (!url || document.getElementById('editor-discussions')) return;

    const query = new URL(location.href).searchParams;
    let activeReview = reviewEnabled && idPattern.test(query.get('review') ?? '') ? query.get('review') : undefined;
    let activeTab = activeReview ? 'review' : 'threads';
    let busy = false;
    let reloadPending = false;
    let selection;
    let pointerSelection;
    let inbox;
    let released = false;
    let disposed = false;
    let editorVersion;
    const requested = query.get('discussion');
    const state = { view: null, drafts: new Map(), thread: idPattern.test(requested ?? '') ? requested : undefined };

    const toolbarButton = button('Discuss', () => open());
    toolbarButton.id = 'editor-discussions';
    toolbarButton.setAttribute('aria-haspopup', 'dialog');
    toolbarButton.setAttribute('aria-controls', 'editor-discussion-dialog');
    toolbarButton.addEventListener('pointerdown', () => { pointerSelection = captureSelection(); });
    toolbar.append(toolbarButton);

    const dialog = element('dialog', '', { id: 'editor-discussion-dialog', className: 'editor-discussion-dialog' });
    const heading = element('h2', 'Discussions', { id: 'editor-discussion-title', tabIndex: -1 });
    dialog.setAttribute('aria-labelledby', heading.id);
    const close = button('Close', () => dialog.close());
    const header = element('header');
    header.append(heading, close);
    const tabs = element('nav');
    tabs.setAttribute('aria-label', 'Discussion views');
    const threadsButton = button('Threads', () => switchTab('threads'));
    const reviewButton = button('Review', () => switchTab('review'));
    const inboxButton = button('Inbox', () => switchTab('inbox'), 'inbox');
    const refresh = button('Refresh', requestReload);
    tabs.append(threadsButton);
    if (reviewEnabled) tabs.append(reviewButton);
    tabs.append(inboxButton, refresh);
    const status = element('p', '', { className: 'editor-discussion-status' });
    status.setAttribute('role', 'status');
    const content = element('div', '', { className: 'editor-discussion-content' });
    dialog.append(header, tabs, status, content);
    document.body.append(dialog);
    dialog.addEventListener('close', () => {
        state.view = null;
        if (!dialog.open) content.replaceChildren();
        if (!released && !disposed) toolbarButton.focus({ preventScroll: true });
        released = false;
    });

    function captureSelection() {
        const revision = snapshot();
        const selected = readSelection();
        return selected && revision ? { ...selected, version: revision.version } : undefined;
    }

    function open() {
        selection = captureSelection() ?? pointerSelection;
        pointerSelection = undefined;
        dialog.showModal();
        heading.focus();
        render();
        requestReload();
    }

    function switchTab(tab) {
        if (tab === activeTab) return;
        activeTab = tab;
        if (tab === 'inbox') inbox = null;
        else state.view = null;
        render();
        requestReload();
    }

    function clearAccess() {
        state.view = null;
        state.drafts.clear();
        state.thread = undefined;
        inbox = null;
        setUnread(0);
        render();
    }

    async function run(action) {
        if (busy || disposed) return;
        busy = true;
        dialog.setAttribute('aria-busy', 'true');
        status.textContent = '';
        try {
            await action();
        } catch (error) {
            status.textContent = error.message;
            if (discussionAccessLost(error)) clearAccess();
        } finally {
            busy = false;
            dialog.removeAttribute('aria-busy');
            if (reloadPending) {
                reloadPending = false;
                requestReload();
            }
        }
    }

    function requestReload() {
        if (busy) reloadPending = true;
        else void run(load);
    }

    async function request(command, endpoint = url) {
        try {
            return await requestDiscussion(endpoint, snapshot()?.csrfToken ?? '', command);
        } catch (error) {
            if (!disposed && (command.action === 'inbox' || command.action === 'read') && discussionAccessLost(error))
                onReadAccessLost?.(error);
            throw error;
        }
    }

    function setUnread(count) {
        toolbarButton.textContent = count ? `Discuss (${count})` : 'Discuss';
        toolbarButton.setAttribute('aria-label', count ? `Discussions, ${count} unread notifications` : 'Discussions');
        inboxButton.textContent = count ? `Inbox (${count})` : 'Inbox';
    }

    async function loadInbox() {
        inbox = await request({ action: 'inbox' });
        setUnread(inbox.unread);
    }

    async function load() {
        if (disposed) return;
        if (activeTab === 'inbox' || !dialog.open) {
            await loadInbox();
            if (dialog.open && activeTab === 'inbox') render();
            return;
        }
        const view = await request({ action: 'read' });
        if (!dialog.open) return;
        const previous = state.view;
        const currentEditorVersion = snapshot()?.version;
        const changed = !previous || previous.version !== view.version || previous.canPost !== view.canPost ||
            previous.canWrite !== view.canWrite || editorVersion !== currentEditorVersion ||
            previous.documentVersion !== view.documentVersion ||
            JSON.stringify(previous.recipients) !== JSON.stringify(view.recipients) ||
            JSON.stringify(previous.reviewRecipients) !== JSON.stringify(view.reviewRecipients);
        editorVersion = currentEditorVersion;
        applyDiscussionView(state, view);
        if (activeTab !== 'inbox' && changed) render();
    }

    async function change(command, draftKey) {
        await run(async () => {
            try {
                const submitted = draftKey && JSON.stringify(state.drafts.get(draftKey));
                const result = await request({ ...command, version: state.view.version });
                if (draftKey && JSON.stringify(state.drafts.get(draftKey)) === submitted) {
                    state.drafts.delete(draftKey);
                    // Bind the visible composer to a fresh draft before the next network round trip.
                    render();
                }
                if (result?.thread) state.thread = result.thread;
                if (result?.review) activeReview = result.review;
                await load();
                status.textContent = {
                    acceptSuggestion: 'Suggestion accepted. Apply the change in the editor and save it separately.',
                    dismissSuggestion: 'Suggestion dismissed.',
                    requestReview: 'Review requested.',
                    approve: 'Approval recorded for this revision.',
                    requestChanges: 'Changes requested for this revision.',
                    propose: 'Suggestion proposed.',
                }[command.action] ?? 'Discussion updated.';
            } catch (error) {
                if (error.status === 409 || error.status === 422) await load();
                throw error;
            }
        });
    }

    function render() {
        if (!dialog.open) return;
        const focused = content.contains(document.activeElement) ? document.activeElement : null;
        const focusKey = focused?.dataset.discussionFocus;
        const caret = focused instanceof HTMLTextAreaElement ? [focused.selectionStart, focused.selectionEnd] : null;
        threadsButton.setAttribute('aria-pressed', String(activeTab === 'threads'));
        reviewButton.setAttribute('aria-pressed', String(activeTab === 'review'));
        inboxButton.setAttribute('aria-pressed', String(activeTab === 'inbox'));
        content.replaceChildren();
        if (activeTab === 'inbox') renderInbox();
        else if (activeTab === 'review') renderReview();
        else renderThreads();
        if (focusKey) {
            const replacement = [...content.querySelectorAll('[data-discussion-focus]')]
                .find(node => node.dataset.discussionFocus === focusKey && !node.disabled);
            (replacement ?? heading).focus({ preventScroll: true });
            if (caret && replacement instanceof HTMLTextAreaElement) replacement.setSelectionRange(...caret);
        }
    }

    function renderInbox() {
        if (!inbox) return;
        if (!inbox.notices.length) content.append(element('p', 'No notifications.'));
        const list = element('ul', '', { className: 'editor-discussion-items' });
        for (const notice of inbox.notices) {
            const href = sameOriginDiscussionUrl(notice.url, location.href);
            const endpoint = sameOriginDiscussionUrl(notice.api, location.href);
            if (!href || !endpoint) continue;
            const item = element('li');
            const link = element('a', notice.document, { href, target: '_blank', rel: 'noopener' });
            const kind = { assignment: 'Assignment', reviewRequest: 'Review request' }[notice.kind] ?? 'Mention';
            item.append(link, element('p', `${notice.read ? '' : 'Unread · '}${kind} · ${dateFormat.format(new Date(notice.updated))}`));
            if (!notice.read) {
                const mark = button('Mark as read', () => void run(async () => {
                    try {
                        await request({ action: 'readNotice', notice: notice.id }, endpoint);
                    } catch (error) {
                        if (![403, 404, 409].includes(error.status)) throw error;
                        await load();
                        status.textContent = error.status === 409 ? 'The notification changed. Try again.' : 'The notification is no longer available.';
                        return;
                    }
                    await load();
                }), 'notice-' + notice.id);
                mark.setAttribute('aria-label', `Mark ${kind.toLowerCase()} in ${notice.document} as read`);
                item.append(mark);
            }
            list.append(item);
        }
        content.append(list);
        if (inbox.more) content.append(element('p', 'Showing 100 notifications.'));
    }

    function renderReview() {
        const view = state.view;
        if (!view) return;
        const current = snapshot()?.version === view.documentVersion;
        content.append(element('h3', `Review of saved revision ${view.documentRevision}`),
            element('p', 'Approval is advisory. Browser and desktop saves remain available to writers.'));
        if (!current) content.append(element('p', 'Reload the document to review the current saved revision.'));
        const requests = view.reviewRequests;
        if (!requests.length || requests[0].obsolete) content.append(element('p', 'No review requested for this revision.'));

        if (view.canWrite && current) {
            const select = element('select');
            select.append(element('option', 'Any eligible reviewer', { value: '' }));
            for (const recipient of view.reviewRecipients)
                select.append(element('option', recipient.name, { value: recipient.id }));
            const form = element('form', '', { className: 'editor-discussion-assignment' });
            form.append(labelled('Request review from', select),
                element('button', requests.length ? 'Request new review' : 'Request review', { type: 'submit' }));
            form.addEventListener('submit', event => {
                event.preventDefault();
                void change({ action: 'requestReview', documentVersion: view.documentVersion, assignee: select.value || null });
            });
            content.append(form);
        }

        for (const [index, review] of requests.entries()) {
            const item = element('details', '', { open: review.id === activeReview || index === 0 && !review.obsolete });
            const outcome = { approved: 'Approved', changesRequested: 'Changes requested', pending: 'Pending' }[review.state];
            const status = review.obsolete ? `Obsolete · ${outcome}` : review.superseded ? `Superseded · ${outcome}` : outcome;
            item.append(element('summary', `Revision ${review.revision} · ${status}`),
                element('p', `Requested by ${review.requestedBy} · ${dateFormat.format(new Date(review.created))}`),
                element('p', review.reviewer ? `Reviewer: ${review.reviewer}` : 'Open to eligible reviewers'));
            if (review.decidedBy) item.append(element('p',
                `Decision by ${review.decidedBy} · ${dateFormat.format(new Date(review.decidedAt))}`));
            if (review.obsolete) item.append(revisionLink(review.revision));
            if (review.canDecide && current) {
                const decide = action => void change({ action, review: review.id, documentVersion: review.version });
                item.append(button('Approve', () => decide('approve')), button('Request changes', () => decide('requestChanges')));
            }
            content.append(item);
        }
    }

    function renderThreads() {
        const view = state.view;
        if (!view) return;
        const list = element('ul', '', { className: 'editor-discussion-items' });
        for (const thread of [...view.threads].reverse()) {
            const item = element('li');
            const label = thread.suggestion ? `Suggestion · ${suggestionState(thread.suggestion)}` : thread.resolved ? 'Resolved' : 'Open';
            const select = button(`${thread.anchor.label} · ${label} · ${thread.messages.length}`,
                () => { state.thread = thread.id; render(); }, thread.id);
            select.setAttribute('aria-pressed', String(thread.id === state.thread));
            const preview = element('p', thread.messages[0].text, { className: 'editor-discussion-preview' });
            item.append(select, preview);
            list.append(item);
        }
        const canCreate = newDiscussionAvailable(selection, snapshot()?.version, view.documentVersion);
        const compose = button('New thread', () => { state.thread = undefined; render(); });
        if (view.canPost && canCreate && state.thread) content.append(compose);
        if (view.threads.length) content.append(list);
        else content.append(element('p', 'No discussion threads yet.'));
        const thread = view.threads.find(item => item.id === state.thread);
        if (thread) renderThread(thread, view);
        else if (view.canPost && canCreate) renderComposer(view, null, selection.label);
        else if (view.canPost) content.append(element('p', 'Select a location in the saved document, then open Discussions again.'));
    }

    function renderThread(thread, view) {
        const details = element('section', '', { className: 'editor-discussion-thread' });
        details.append(element('h3', thread.anchor.label));
        if (reviewEnabled && thread.suggestion) {
            const suggestion = thread.suggestion;
            details.append(element('p', `Suggestion · ${suggestionState(suggestion)}`));
            if (suggestion.decidedBy) details.append(element('p',
                `Decision by ${suggestion.decidedBy} · ${dateFormat.format(new Date(suggestion.decidedAt))}`));
            if (suggestion.state === 'accepted') details.append(element('p', 'Apply accepted changes in the editor and save them separately.'));
            if (view.canWrite && suggestion.state === 'pending' && !suggestion.obsolete && thread.anchor.version === snapshot()?.version) {
                const decide = action => void change({ action, thread: thread.id, documentVersion: thread.anchor.version });
                details.append(element('p', 'Accepting records a decision. Apply the proposed edit separately.'),
                    button('Accept suggestion', () => decide('acceptSuggestion')),
                    button('Dismiss suggestion', () => decide('dismissSuggestion')));
            }
        }
        const revisionText = `Revision ${thread.anchor.revision}`;
        if (thread.anchor.version === snapshot()?.version && thread.anchor.version === view.documentVersion) {
            details.append(element('p', revisionText), goTo('Go to location', jumpTo));
        } else if (openSavedLocation) {
            details.append(goTo(`Open revision ${thread.anchor.revision}`, openSavedLocation));
        } else {
            details.append(revisionLink(thread.anchor.revision));
        }

        function goTo(label, navigate) {
            return button(label, () => {
                released = true;
                dialog.close();
                const result = navigate(thread.anchor);
                if (result !== true) {
                    dialog.addEventListener('close', () => {
                        open();
                        status.textContent = result || 'This location is unavailable.';
                    }, { once: true });
                }
            });
        }
        if (thread.assignedTo) details.append(element('p', `Assigned to ${thread.assignedTo}`));
        for (const message of thread.messages) {
            const entry = element('article');
            entry.append(element('p', `${message.author} · ${dateFormat.format(new Date(message.created))}`),
                element('p', message.text, { className: 'editor-discussion-text' }));
            if (message.mentions.length) entry.append(element('p', message.mentions.map(name => '@' + name).join(', ')));
            details.append(entry);
        }
        if (view.canPost) {
            details.append(button(thread.resolved ? 'Reopen' : 'Resolve', () =>
                void change({ action: thread.resolved ? 'reopen' : 'resolve', thread: thread.id })));
            if (!thread.resolved && (view.recipients.length || thread.assignedTo))
                details.append(assignment(view, thread.assignee, null, value =>
                    void change({ action: 'assign', thread: thread.id, assignee: value || null })));
        }
        content.append(details);
        if (view.canPost && !thread.resolved) renderComposer(view, thread);
    }

    function assignment(view, value, onChange, onAssign) {
        const select = element('select');
        select.append(element('option', 'Nobody', { value: '' }));
        for (const recipient of view.recipients) select.append(element('option', recipient.name, { value: recipient.id }));
        select.value = value || '';
        if (onChange) select.addEventListener('change', () => onChange(select.value));
        const control = element('div', '', { className: 'editor-discussion-assignment' });
        control.append(labelled('Assign to', select));
        if (onAssign) control.append(button('Update assignment', () => onAssign(select.value)));
        return control;
    }

    function renderComposer(view, thread, label) {
        const key = thread?.id ?? 'new';
        const draft = state.drafts.get(key) ?? { text: '', mentions: [], assignee: '' };
        state.drafts.set(key, draft);
        const form = element('form', '', { className: 'editor-discussion-form' });
        if (label) form.append(element('h3', 'Discuss ' + label));
        const entry = element('textarea', '', { maxLength: textLimit, required: true, rows: 4, value: draft.text });
        entry.dataset.discussionFocus = 'message';
        entry.addEventListener('input', () => { draft.text = entry.value; });
        form.append(labelled(thread ? 'Reply' : 'Message', entry));
        if (view.recipients.length) {
            const details = element('details', '', { className: 'editor-discussion-mentions', open: draft.mentions.length > 0 });
            details.append(element('summary', '@Mention people'));
            const recipients = element('div');
            for (const recipient of view.recipients) {
                const check = element('input', '', { type: 'checkbox', checked: draft.mentions.includes(recipient.id) });
                check.addEventListener('change', () => {
                    if (!check.checked) draft.mentions = draft.mentions.filter(id => id !== recipient.id);
                    else if (draft.mentions.length < mentionLimit) draft.mentions.push(recipient.id);
                    else {
                        check.checked = false;
                        status.textContent = 'Select up to eight people per message.';
                    }
                });
                const option = element('label');
                option.append(check, document.createTextNode(recipient.name));
                recipients.append(option);
            }
            details.append(recipients);
            form.append(details);
            if (!thread) form.append(assignment(view, draft.assignee, value => { draft.assignee = value; }));
        }
        form.append(element('button', thread ? 'Post reply' : 'Start thread', { type: 'submit' }));
        const propose = thread || !reviewEnabled ? null : element('button', 'Propose change', { type: 'submit' });
        if (propose) form.append(propose);
        form.addEventListener('submit', event => {
            event.preventDefault();
            if (!entry.value.trim()) {
                status.textContent = 'Enter a message.';
                entry.focus();
                return;
            }
            if (!thread && !newDiscussionAvailable(selection, snapshot()?.version, state.view.documentVersion)) {
                status.textContent = 'The document changed. Choose a location in the current revision.';
                return;
            }
            void change({
                action: thread ? 'reply' : propose && event.submitter === propose ? 'propose' : 'create',
                text: entry.value, mentions: draft.mentions,
                ...(thread ? { thread: thread.id } : {
                    documentVersion: selection.version, anchor: selection.location, assignee: draft.assignee || null,
                }),
            }, key);
        });
        content.append(form);
    }

    if (state.thread || activeReview) open();
    else requestReload();
    const timer = setInterval(() => {
        if (document.hidden || busy) return;
        void run(async () => {
            await load();
            if (dialog.open && activeTab !== 'inbox') await loadInbox();
        });
    }, 45_000);
    window.addEventListener('pagehide', onPageHide);

    function onPageHide(event) {
        if (!event.persisted) clearInterval(timer);
        if (dialog.open) dialog.close();
        clearAccess();
        content.replaceChildren();
    }

    return {
        update() {
            const version = snapshot()?.version;
            if (version === editorVersion) return;
            editorVersion = version;
            render();
        },
        destroy() {
            disposed = true;
            onPageHide({ persisted: false });
            window.removeEventListener('pagehide', onPageHide);
            toolbarButton.remove();
            dialog.remove();
        },
    };
}
