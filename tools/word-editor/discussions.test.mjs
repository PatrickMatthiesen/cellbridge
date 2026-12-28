import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { JSDOM } from 'jsdom';
import { closeAfterTest } from './test-assets.mjs';

const bundle = await build({
    entryPoints: [fileURLToPath(new URL('../../src/CellBridge.Editors.AspNetCore/Assets/discussions.js', import.meta.url))],
    bundle: true, globalName: 'Discussions', format: 'iife', write: false,
});
const id = 'b884d24a-172c-4c3e-83a8-f51ab1d41e67';
const thread = '1b94efe5-d276-4e8d-a5fe-472967a72ec8';
const review = '269e1362-29a1-44db-99fa-71e0cea77f12';
const page = '/portal/editors/workbooks/' + id;
const api = '/portal/editors/api/workbooks/' + id + '/discussions';
const stamp = '2026-12-27T14:00:00+00:00';
const candidate = { id: 'target', name: '<img src=x onerror=alert(1)>' };
const location = { sheet: 0, row: 1, column: 2, endRow: 2, endColumn: 4 };

function open(t, { deepLink = '', endpoint = api } = {}) {
    const { window } = new JSDOM(`<body data-discussion-url="${endpoint}"><header class="masthead"></header></body>`, {
        url: 'https://cellbridge.test' + page + deepLink, runScripts: 'outside-only', pretendToBeVisual: true,
    });
    closeAfterTest(t, window);
    const { document } = window;
    const dialogType = window.HTMLDialogElement.prototype;
    dialogType.showModal = function () { this.open = true; };
    dialogType.close = function () {
        this.open = false;
        window.queueMicrotask(() => this.dispatchEvent(new window.Event('close')));
    };

    const view = { version: 0, canPost: true, canWrite: false, documentVersion: 'saved-v1', documentRevision: '1',
        recipients: [candidate], reviewRecipients: [candidate], threads: [], reviewRequests: [] };
    const inbox = { unread: 0, notices: [], more: false };
    const controls = { conflict: false, forbidden: false, signedOut: false, jumps: [], calls: [] };
    const editor = { canWrite: false, version: 'saved-v1', csrfToken: 'request-token' };
    window.fetch = async (url, options) => {
        const command = JSON.parse(options.body);
        assert.equal(url, api);
        assert.equal(options.method, 'POST');
        assert.equal(options.credentials, 'same-origin');
        assert.equal(options.redirect, 'manual');
        assert.equal(options.headers['X-CellBridge-CSRF'], 'request-token');
        controls.calls.push(command);
        if (controls.signedOut) return { type: 'opaqueredirect', status: 0 };
        if (controls.forbidden) return Response.json({ error: 'Access changed.' }, { status: 403 });
        if (command.action === 'inbox') return Response.json(inbox);
        if (command.action === 'read') return Response.json(view);
        if (command.action === 'readNotice') {
            inbox.notices.find(item => item.id === command.notice).read = true;
            inbox.unread = 0;
            return new Response(null, { status: 204 });
        }
        if (controls.conflict) {
            view.version++;
            controls.conflict = false;
            return Response.json({ error: 'Discussion changed.' }, { status: 409 });
        }
        if (command.action === 'create' || command.action === 'propose') {
            view.version++;
            view.threads = [{
                id: thread, anchor: { version: editor.version, revision: '1', label: 'Plan!C2:E3', ...location },
                messages: [{ author: 'Reviewer', text: command.text, created: stamp, mentions: [candidate.name] }],
                assignedTo: candidate.name, assignee: candidate.id, resolved: false,
                suggestion: command.action === 'propose' ? { state: 'pending', obsolete: false } : null,
            }];
        }
        if (command.action === 'acceptSuggestion' || command.action === 'dismissSuggestion') {
            view.version++;
            view.threads[0].suggestion = {
                state: command.action === 'acceptSuggestion' ? 'accepted' : 'dismissed',
                obsolete: false, decidedBy: 'Writer', decidedAt: stamp,
            };
        }
        if (command.action === 'requestReview') {
            view.version++;
            view.reviewRequests.unshift({
                id: review, version: command.documentVersion, revision: view.documentRevision, requestedBy: 'Writer',
                reviewer: candidate.name, created: stamp, obsolete: false, superseded: false, state: 'pending', canDecide: false,
            });
            return Response.json({ review });
        }
        if (command.action === 'approve' || command.action === 'requestChanges') {
            view.version++;
            Object.assign(view.reviewRequests[0], {
                state: command.action === 'approve' ? 'approved' : 'changesRequested',
                canDecide: false, decidedBy: 'Reviewer', decidedAt: stamp,
            });
            return Response.json({ review });
        }
        return Response.json({ thread });
    };
    window.eval(bundle.outputFiles[0].text);
    window.Discussions.mountDiscussions({
        snapshot: () => editor,
        readSelection: () => ({ location, label: 'Plan!C2:E3' }),
        jumpTo: anchor => { controls.jumps.push(anchor); return true; },
    });
    const dialog = document.querySelector('dialog');
    const byText = text => [...dialog.querySelectorAll('button')].find(button => button.textContent === text);
    return { window, document, dialog, view, editor, inbox, controls, byText };
}

test('a reader with review rights can create a thread, explicitly select a mention and recover a conflicted draft', async t => {
    const { window, document, dialog, view, controls, byText } = open(t);
    await setImmediate();
    document.getElementById('editor-discussions').click();
    await setImmediate();
    assert.ok(dialog.open);
    assert.equal(dialog.getAttribute('aria-labelledby'), 'editor-discussion-title');
    assert.match(dialog.textContent, /Discuss Plan!C2:E3/);
    const draft = dialog.querySelector('textarea');
    draft.value = '@Someone <script>alert(1)</script>';
    draft.dispatchEvent(new window.Event('input'));
    draft.focus();
    draft.setSelectionRange(3, 5);
    const check = dialog.querySelector('input[type="checkbox"]');
    check.checked = true;
    check.dispatchEvent(new window.Event('change'));
    const assignee = dialog.querySelector('select');
    assignee.value = candidate.id;
    assignee.dispatchEvent(new window.Event('change'));

    controls.conflict = true;
    dialog.querySelector('form').dispatchEvent(new window.Event('submit', { cancelable: true }));
    await setImmediate();
    assert.match(dialog.querySelector('[role="status"]').textContent, /Discussion changed/);
    assert.equal(dialog.querySelector('textarea').value, draft.value);
    assert.equal(dialog.querySelector('textarea').selectionStart, 3);
    assert.equal(dialog.querySelector('input').checked, true);
    dialog.querySelector('form').dispatchEvent(new window.Event('submit', { cancelable: true }));
    await setImmediate();
    const posted = controls.calls.filter(command => command.action === 'create');
    assert.deepEqual(posted.map(command => command.version), [0, 1]);
    assert.deepEqual(posted[1], {
        action: 'create', version: 1, text: draft.value, mentions: [candidate.id], assignee: candidate.id,
        documentVersion: 'saved-v1', anchor: location,
    });
    assert.match(dialog.textContent, /<script>alert/);
    assert.equal(dialog.querySelectorAll('img, script').length, 0);
    assert.match(dialog.textContent, /Assigned to <img/);
    assert.equal(dialog.querySelector('textarea').value, '');

    byText('Go to location').click();
    await setImmediate();
    assert.equal(controls.jumps[0].label, 'Plan!C2:E3');
    assert.equal(dialog.open, false);
    view.documentVersion = 'saved-v2';
    document.getElementById('editor-discussions').click();
    await setImmediate();
    assert.equal(byText('Go to location'), undefined);
    assert.equal(dialog.querySelector('a').getAttribute('href'), page + '?revision=1');
});

test('a pending reply keeps subsequent edits when the server confirms the post', async t => {
    const { window, document, dialog, view, controls, byText } = open(t);
    await setImmediate();
    document.getElementById('editor-discussions').click();
    await setImmediate();
    const type = text => {
        const field = dialog.querySelector('textarea');
        field.value = text;
        field.dispatchEvent(new window.Event('input'));
    };
    type('Start here');
    byText('Start thread').click();
    await setImmediate();
    type('First reply');
    byText('Post reply').click();
    // The request has captured the first reply. Type before the response reloads the view.
    view.version++;
    type('Next reply');
    dialog.querySelector('input[type="checkbox"]').click();
    await setImmediate();
    const posted = controls.calls.find(command => command.action === 'reply');
    assert.equal(posted.text, 'First reply');
    assert.deepEqual(posted.mentions, []);
    assert.equal(dialog.querySelector('textarea').value, 'Next reply');
    assert.equal(dialog.querySelector('input[type="checkbox"]').checked, true);

    // This time the reply is acknowledged before the user types, but the refresh is slow.
    const fetch = window.fetch;
    let resume;
    const pending = new Promise(resolve => { resume = resolve; });
    window.fetch = async (url, options) => {
        if (JSON.parse(options.body).action === 'read') await pending;
        return fetch(url, options);
    };
    byText('Post reply').click();
    view.version++;
    await setImmediate();
    assert.equal(dialog.querySelector('textarea').value, '');
    assert.equal(dialog.querySelector('input[type="checkbox"]').checked, false);
    type('While refreshing');
    dialog.querySelector('input[type="checkbox"]').click();
    resume();
    await setImmediate();
    assert.equal(dialog.querySelector('textarea').value, 'While refreshing');
    assert.equal(dialog.querySelector('input[type="checkbox"]').checked, true);
});

test('the inbox clears a read indicator, and refreshing after revocation clears discussion content', async t => {
    const { document, dialog, inbox, view, controls, byText } = open(t, { deepLink: '?discussion=' + thread });
    view.threads = [{
        id: thread, anchor: { version: 'saved-v1', revision: '1', label: 'Plan!C2:E3', ...location },
        messages: [{ author: 'Owner', text: 'Private review text', created: stamp, mentions: [] }], resolved: true,
    }];
    view.canPost = false;
    await setImmediate();
    // Load the target after supplying the saved server view to the fixture.
    byText('Refresh').click();
    await setImmediate();
    dialog.querySelector('.editor-discussion-items button').click();
    assert.match(dialog.textContent, /Private review text/);
    assert.equal(dialog.querySelector('textarea'), null);
    inbox.unread = 1;
    inbox.notices = [{ id, document: '<Private workbook>', kind: 'mention', updated: stamp, read: false,
        url: page + '?discussion=' + thread, api }];
    byText('Inbox').click();
    await setImmediate();
    assert.match(document.getElementById('editor-discussions').getAttribute('aria-label'), /1 unread/);
    assert.equal(dialog.querySelector('a').textContent, '<Private workbook>');
    byText('Mark as read').click();
    await setImmediate();
    assert.equal(byText('Mark as read'), undefined);
    assert.equal(document.getElementById('editor-discussions').textContent, 'Discuss');
    assert.equal(controls.calls.at(-2).notice, id);

    controls.forbidden = true;
    byText('Threads').click();
    await setImmediate();
    assert.match(dialog.querySelector('[role="status"]').textContent, /Access changed/);
    assert.doesNotMatch(dialog.textContent, /Private review text|Private workbook/);

    controls.forbidden = false;
    byText('Refresh').click();
    await setImmediate();
    dialog.querySelector('.editor-discussion-items button').click();
    assert.match(dialog.textContent, /Private review text/);
    controls.signedOut = true;
    byText('Refresh').click();
    await setImmediate();
    assert.match(dialog.querySelector('[role="status"]').textContent, /Sign in/);
    assert.doesNotMatch(dialog.textContent, /Private review text/);
});

test('the shared UI stays unmounted if the host omitted the review endpoint', async t => {
    const { document, controls } = open(t, { endpoint: '' });
    await setImmediate();
    assert.equal(document.querySelector('dialog, #editor-discussions'), null);
    assert.deepEqual(controls.calls, []);
});

test('a reviewer proposes against the saved selection and controls follow write access and proposal state', async t => {
    const { window, document, dialog, view, editor, controls, byText } = open(t);
    await setImmediate();
    document.getElementById('editor-discussions').click();
    await setImmediate();
    const entry = dialog.querySelector('textarea');
    entry.value = '<strong>Proposed text</strong>';
    byText('Propose change').click();
    await setImmediate();
    assert.deepEqual(controls.calls.find(command => command.action === 'propose'), {
        action: 'propose', version: 0, documentVersion: 'saved-v1', anchor: location,
        text: '<strong>Proposed text</strong>', mentions: [], assignee: null,
    });
    assert.match(dialog.textContent, /Suggestion · Pending/);
    assert.equal(dialog.querySelector('strong'), null);
    assert.equal(byText('Accept suggestion'), undefined);
    view.canWrite = true;
    byText('Refresh').click();
    await setImmediate();
    assert.ok(byText('Dismiss suggestion'));
    byText('Accept suggestion').click();
    await setImmediate();
    assert.deepEqual(controls.calls.find(command => command.action === 'acceptSuggestion'), {
        action: 'acceptSuggestion', version: 1, documentVersion: 'saved-v1', thread,
    });
    assert.match(dialog.textContent, /Suggestion · Accepted/);
    assert.match(dialog.textContent, /Decision by Writer/);
    assert.match(dialog.textContent, /save them separately/);
    assert.equal(byText('Dismiss suggestion'), undefined);
    assert.equal(editor.version, 'saved-v1');
    assert.equal(controls.calls.filter(command => command.action === 'save').length, 0);

    view.documentVersion = 'saved-v2';
    view.threads[0].suggestion.obsolete = true;
    byText('Refresh').click();
    await setImmediate();
    assert.match(dialog.textContent, /Suggestion · Obsolete · Accepted/);
    assert.equal(dialog.querySelector('a').getAttribute('href'), page + '?revision=1');
});

test('writers can request review and reviewers can decide only the current saved revision', async t => {
    const { document, dialog, view, editor, controls, byText } = open(t);
    view.canWrite = true;
    await setImmediate();
    document.getElementById('editor-discussions').click();
    byText('Review').click();
    await setImmediate();
    assert.match(dialog.textContent, /Review of saved revision 1/);
    assert.match(dialog.textContent, /Approval is advisory/);
    dialog.querySelector('select').value = candidate.id;
    byText('Request review').click();
    await setImmediate();
    assert.deepEqual(controls.calls.find(command => command.action === 'requestReview'), {
        action: 'requestReview', version: 0, documentVersion: 'saved-v1', assignee: candidate.id,
    });
    assert.match(dialog.textContent, /Revision 1 · Pending/);
    assert.match(dialog.textContent, /Requested by Writer/);
    assert.equal(byText('Approve'), undefined);
    assert.equal(dialog.querySelector('img'), null);

    view.canWrite = false;
    view.reviewRequests[0].canDecide = true;
    editor.version = 'stale-editor';
    byText('Refresh').click();
    await setImmediate();
    assert.equal(byText('Request new review'), undefined);
    assert.equal(byText('Approve'), undefined);
    editor.version = 'saved-v1';
    byText('Refresh').click();
    await setImmediate();
    assert.ok(byText('Request changes'));
    byText('Approve').click();
    await setImmediate();
    assert.deepEqual(controls.calls.find(command => command.action === 'approve'), {
        action: 'approve', version: 1, documentVersion: 'saved-v1', review,
    });
    assert.match(dialog.textContent, /Decision by Reviewer/);
    assert.match(dialog.textContent, /Revision 1 · Approved/);
    view.documentVersion = 'saved-v2';
    view.documentRevision = '2';
    view.reviewRequests[0].obsolete = true;
    byText('Refresh').click();
    await setImmediate();
    assert.match(dialog.textContent, /Revision 1 · Obsolete · Approved/);
    assert.match(dialog.textContent, /No review requested for this revision/);
    assert.equal(dialog.querySelector('a').getAttribute('href'), page + '?revision=1');
});

test('review request inbox links open the review tab without exposing HTML', async t => {
    const { dialog, inbox, byText } = open(t, { deepLink: '?review=' + review });
    inbox.unread = 1;
    inbox.notices = [{ id, document: '<Private workbook>', kind: 'reviewRequest', updated: stamp, read: false,
        url: page + '?review=' + review, api }];
    await setImmediate();
    assert.ok(dialog.open);
    assert.equal(byText('Review').getAttribute('aria-pressed'), 'true');
    byText('Inbox').click();
    await setImmediate();
    assert.equal(dialog.querySelector('a').getAttribute('href'), page + '?review=' + review);
    assert.match(dialog.textContent, /Review request/);
});
