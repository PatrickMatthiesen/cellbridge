import {
    applyDiscussionView, discussionAccessLost, newDiscussionAvailable, requestDiscussion, sameOriginDiscussionUrl,
} from './discussions-state.js';

const textLimit = 2000;
const mentionLimit = 8;
const idPattern = /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i;
const dateFormat = new Intl.DateTimeFormat(undefined, { dateStyle: 'medium', timeStyle: 'short' });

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

export function mountDiscussions({ snapshot, readSelection, jumpTo }) {
    const url = sameOriginDiscussionUrl(document.body.dataset.discussionUrl, location.href);
    if (!url || document.getElementById('editor-discussions')) return;

    let activeTab = 'threads';
    let busy = false;
    let reloadPending = false;
    let selection;
    let pointerSelection;
    let inbox;
    let released = false;
    const requested = new URL(location.href).searchParams.get('discussion');
    const state = { view: null, drafts: new Map(), thread: idPattern.test(requested ?? '') ? requested : undefined };

    const toolbarButton = button('Discuss', () => open());
    toolbarButton.id = 'editor-discussions';
    toolbarButton.setAttribute('aria-haspopup', 'dialog');
    toolbarButton.setAttribute('aria-controls', 'editor-discussion-dialog');
    toolbarButton.addEventListener('pointerdown', () => { pointerSelection = captureSelection(); });
    document.querySelector('.masthead').append(toolbarButton);

    const dialog = element('dialog', '', { id: 'editor-discussion-dialog', className: 'editor-discussion-dialog' });
    const heading = element('h2', 'Discussions', { id: 'editor-discussion-title', tabIndex: -1 });
    dialog.setAttribute('aria-labelledby', heading.id);
    const close = button('Close', () => dialog.close());
    const header = element('header');
    header.append(heading, close);
    const tabs = element('nav');
    tabs.setAttribute('aria-label', 'Discussion views');
    const threadsButton = button('Threads', () => switchTab('threads'));
    const inboxButton = button('Mentions and assignments', () => switchTab('inbox'), 'inbox');
    const refresh = button('Refresh', requestReload);
    tabs.append(threadsButton, inboxButton, refresh);
    const status = element('p', '', { className: 'editor-discussion-status' });
    status.setAttribute('role', 'status');
    const content = element('div', '', { className: 'editor-discussion-content' });
    dialog.append(header, tabs, status, content);
    document.body.append(dialog);
    dialog.addEventListener('close', () => {
        state.view = null;
        if (!dialog.open) content.replaceChildren();
        if (!released) toolbarButton.focus({ preventScroll: true });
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
        if (busy) return;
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

    function request(command, endpoint = url) {
        return requestDiscussion(endpoint, snapshot()?.csrfToken ?? '', command);
    }

    function setUnread(count) {
        toolbarButton.textContent = count ? `Discuss (${count})` : 'Discuss';
        toolbarButton.setAttribute('aria-label', count ? `Discussions, ${count} unread notifications` : 'Discussions');
        inboxButton.textContent = count ? `Mentions and assignments (${count})` : 'Mentions and assignments';
    }

    async function loadInbox() {
        inbox = await request({ action: 'inbox' });
        setUnread(inbox.unread);
    }

    async function load() {
        if (activeTab === 'inbox' || !dialog.open) {
            await loadInbox();
            if (dialog.open && activeTab === 'inbox') render();
            return;
        }
        const view = await request({ action: 'read' });
        if (!dialog.open) return;
        const previous = state.view;
        const changed = !previous || previous.version !== view.version || previous.canPost !== view.canPost ||
            previous.documentVersion !== view.documentVersion || JSON.stringify(previous.recipients) !== JSON.stringify(view.recipients);
        applyDiscussionView(state, view);
        if (activeTab === 'threads' && changed) render();
    }

    async function change(command, draftKey) {
        await run(async () => {
            try {
                const result = await request({ ...command, version: state.view.version });
                if (draftKey) state.drafts.delete(draftKey);
                if (result?.thread) state.thread = result.thread;
                await load();
                status.textContent = 'Discussion updated.';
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
        inboxButton.setAttribute('aria-pressed', String(activeTab === 'inbox'));
        content.replaceChildren();
        if (activeTab === 'inbox') renderInbox();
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
        if (!inbox.notices.length) content.append(element('p', 'No mentions or assignments.'));
        const list = element('ul', '', { className: 'editor-discussion-items' });
        for (const notice of inbox.notices) {
            const href = sameOriginDiscussionUrl(notice.url, location.href);
            const endpoint = sameOriginDiscussionUrl(notice.api, location.href);
            if (!href || !endpoint) continue;
            const item = element('li');
            const link = element('a', notice.document, { href, target: '_blank', rel: 'noopener' });
            const kind = notice.kind === 'assignment' ? 'Assignment' : 'Mention';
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

    function renderThreads() {
        const view = state.view;
        if (!view) return;
        const list = element('ul', '', { className: 'editor-discussion-items' });
        for (const thread of [...view.threads].reverse()) {
            const item = element('li');
            const select = button(`${thread.anchor.label} · ${thread.resolved ? 'Resolved' : 'Open'} · ${thread.messages.length}`,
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
        const revisionText = `Revision ${thread.anchor.revision}`;
        if (thread.anchor.version === snapshot()?.version && thread.anchor.version === view.documentVersion) {
            details.append(element('p', revisionText), button('Go to location', () => {
                released = true;
                dialog.close();
                const result = jumpTo(thread.anchor);
                if (result !== true) {
                    dialog.addEventListener('close', () => {
                        open();
                        status.textContent = result || 'This location is unavailable.';
                    }, { once: true });
                }
            }));
        } else {
            const previous = new URL(location.href);
            previous.searchParams.delete('discussion');
            previous.searchParams.set('revision', thread.anchor.revision);
            details.append(element('a', `Open ${revisionText.toLowerCase()}`, {
                href: previous.pathname + previous.search, target: '_blank', rel: 'noopener',
            }));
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
                action: thread ? 'reply' : 'create', text: entry.value, mentions: draft.mentions,
                ...(thread ? { thread: thread.id } : {
                    documentVersion: selection.version, anchor: selection.location, assignee: draft.assignee || null,
                }),
            }, key);
        });
        content.append(form);
    }

    if (state.thread) open();
    else requestReload();
    const timer = setInterval(() => {
        if (document.hidden || busy) return;
        void run(async () => {
            await load();
            if (dialog.open && activeTab === 'threads') await loadInbox();
        });
    }, 45_000);
    window.addEventListener('pagehide', event => {
        if (!event.persisted) clearInterval(timer);
        if (dialog.open) dialog.close();
        clearAccess();
        content.replaceChildren();
    });
}
