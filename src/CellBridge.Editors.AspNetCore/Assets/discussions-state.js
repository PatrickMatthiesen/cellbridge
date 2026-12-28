export function newDiscussionAvailable(selection, editorVersion, documentVersion) {
    return Boolean(selection?.location && selection.version === editorVersion && selection.version === documentVersion);
}

export function applyDiscussionView(state, view) {
    state.view = view;
    if (!view.canPost) state.drafts.clear();
    if (!view.threads.some(thread => thread.id === state.thread)) state.thread = undefined;

    const available = new Set(view.recipients.map(recipient => recipient.id));
    for (const draft of state.drafts.values()) {
        draft.mentions = draft.mentions.filter(id => available.has(id));
        if (!available.has(draft.assignee)) draft.assignee = '';
    }
}

export function discussionAccessLost(error) {
    return [401, 403, 404, 415].includes(error.status);
}

export function sameOriginDiscussionUrl(url, current) {
    if (typeof url !== 'string' || !url.startsWith('/') || url.startsWith('//')) return null;
    const target = new URL(url, current);
    return target.origin === new URL(current).origin ? target.pathname + target.search : null;
}

export async function requestDiscussion(url, csrfToken, command, fetcher = fetch) {
    const response = await fetcher(url, {
        method: 'POST',
        credentials: 'same-origin',
        redirect: 'manual',
        headers: { 'Content-Type': 'application/json', 'X-CellBridge-CSRF': csrfToken },
        body: JSON.stringify(command),
    });
    if (response.type === 'opaqueredirect' || response.status >= 300 && response.status < 400) {
        throw Object.assign(new Error('Sign in to open discussions.'), { status: 401 });
    }
    if (response.status === 204) return null;
    const result = await response.json().catch(() => null);
    if (response.ok && result) return result;
    throw Object.assign(new Error(result?.error ?? 'Could not load discussions.'), { status: response.status });
}
