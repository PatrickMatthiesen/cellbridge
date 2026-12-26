import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertSameNode } from './test-assets.mjs';
import {
    id, cell, sheet, view, conflict, base, fresh, saved, openWorkbook, openWorkbookWithResponder,
} from './workbook-merge.fixture.mjs';

test('a workbook without a presence scope does not send presence requests', async t => {
    const editor = await openWorkbook(t, base);
    await editor.advance(10000);
    assert.deepEqual(editor.presenceRequests, []);
    assert.deepEqual(editor.methods(), ['GET']);
});

test('an overlapping draft opened during the recovery read stays editable and blocks the retry', async t => {
    const get = Promise.withResolvers();
    const editor = await openWorkbook(t, base, conflict, () => get.promise);
    editor.edit('A1', 'local');
    editor.autoSave();
    await setImmediate();
    editor.edit('B1', 'unsaved draft', { draft: true });
    get.resolve(Response.json(fresh));
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET']);
    assert.equal(editor.status(), 'Reload required');
    assert.equal(editor.value.value, 'unsaved draft');
    assertSameNode(editor.value.ownerDocument.activeElement, editor.value);
    assert.equal(editor.element('cell-A1').textContent, 'local');
});

test('a draft opened during the retry starts from the fresh cell and survives completion', async t => {
    const post = Promise.withResolvers();
    const final = view(4, [sheet('Sheet1', [cell('A1', 'local'), cell('B1', 'new draft based on peer')])]);
    const editor = await openWorkbook(t, base, conflict, fresh, () => post.promise, final);
    editor.edit('A1', 'local');
    editor.save();
    await setImmediate();
    editor.select('B1');
    assert.equal(editor.value.value, 'peer');
    editor.edit('B1', 'new draft based on peer', { draft: true });
    post.resolve(Response.json(saved));
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    assert.equal(editor.status(), 'Unsaved changes');
    assert.equal(editor.value.value, 'new draft based on peer');
    assertSameNode(editor.value.ownerDocument.activeElement, editor.value);
    assert.equal(editor.element('cell-A1').textContent, 'local');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[4], {
        method: 'POST', token: 'token-3', body: { version: 'v3',
            changes: [{ sheet: 'Sheet1', address: 'B1', value: 'new draft based on peer' }] },
    });
    assert.equal(editor.status(), 'Saved');
});

test('the retry includes newer committed edits and omits edits undone during the reread', async t => {
    const get = Promise.withResolvers();
    const final = view(3, [sheet('Sheet1', [...fresh.sheets[0].cells, cell('C1', 'newer edit')])]);
    const editor = await openWorkbook(t, base, conflict, () => get.promise, final);
    editor.edit('A1', 'withdrawn edit');
    editor.save();
    await setImmediate();
    editor.element('undo').click();
    editor.edit('C1', 'newer edit');
    get.resolve(Response.json(fresh));
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    assert.deepEqual(editor.requests[3].body.changes, [{ sheet: 'Sheet1', address: 'C1', value: 'newer edit' }]);
    assert.equal(editor.status(), 'Saved');
    assert.equal(editor.element('cell-A1').textContent, 'original');
    assert.equal(editor.element('cell-B1').textContent, 'peer');
});

test('a change committed during the reread blocks the retry if it overlaps a server edit', async t => {
    const get = Promise.withResolvers();
    const editor = await openWorkbook(t, base, conflict, () => get.promise);
    editor.edit('A1', 'local');
    editor.save();
    await setImmediate();
    editor.edit('B1', 'newer edit');
    get.resolve(Response.json(fresh));
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET']);
    assert.equal(editor.status(), 'Reload required');
    assert.equal(editor.element('cell-A1').textContent, 'local');
    assert.equal(editor.element('cell-B1').textContent, 'newer edit');
});

test('an undo during the retry remains pending against the saved revision', async t => {
    const post = Promise.withResolvers();
    const restored = { ...fresh, version: 'v4' };
    const editor = await openWorkbook(t, base, conflict, fresh, () => post.promise, restored);
    editor.edit('A1', 'local');
    editor.autoSave();
    await setImmediate();
    editor.element('undo').click();
    post.resolve(Response.json(saved));
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    assert.equal(editor.status(), 'Unsaved changes');
    assert.equal(editor.element('cell-A1').textContent, 'original');
    assert.equal(editor.element('cell-B1').textContent, 'peer');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[4], {
        method: 'POST', token: 'token-3', body: { version: 'v3',
            changes: [{ sheet: 'Sheet1', address: 'A1', value: 'original' }] },
    });
    assert.equal(editor.status(), 'Saved');
});

test('undo history cannot restore stale values on a newly refreshed cell', async t => {
    const firstSave = view(2, [sheet('Sheet1', [cell('A1', 'original'), cell('B1', 'previous local')])]);
    const peerSave = { ...fresh, version: 'v3' };
    const mergedSave = { ...saved, version: 'v4' };
    const editor = await openWorkbook(t, base, firstSave, conflict, peerSave, mergedSave);
    editor.edit('B1', 'previous local');
    editor.save();
    await setImmediate();
    editor.edit('A1', 'local');
    editor.save();
    await setImmediate();
    assert.equal(editor.element('undo').disabled, false);
    editor.element('undo').click();
    assert.equal(editor.element('undo').disabled, true);
    assert.equal(editor.element('cell-A1').textContent, 'original');
    assert.equal(editor.element('cell-B1').textContent, 'peer');
});

test('redo history cannot restore a value over a newly refreshed cell', async t => {
    const editor = await openWorkbook(t, base, conflict, fresh, saved);
    editor.edit('A1', 'local');
    editor.edit('B1', 'undone local change');
    editor.element('undo').click();
    assert.equal(editor.element('redo').disabled, false);
    editor.save();
    await setImmediate();
    assert.equal(editor.status(), 'Saved');
    assert.equal(editor.element('redo').disabled, true);
    assert.equal(editor.element('cell-B1').textContent, 'peer');
});

const scoped = data => ({ ...data, presenceScope: 'workbook-generation' });

for (const delayRead of [false, true]) {
    test(`a reconnect hold stops automatic conflict recovery with a delayed ${delayRead ? 'fresh GET' : '409'}`, async t => {
        const delayed = Promise.withResolvers();
        const latest = scoped(fresh);
        const merged = scoped(view(3, [sheet('Sheet1', [...saved.sheets[0].cells, cell('C1', 'offline edit')])]));
        const editor = await openWorkbookWithResponder(t, scoped(base), (request, index) => {
            if (index === 1) return delayRead ? conflict : () => delayed.promise;
            if (request.method === 'GET') return delayRead && index === 2 ? () => delayed.promise : latest;
            return request.body.version === latest.version ? merged : conflict;
        });
        const syncStatus = editor.value.ownerDocument.querySelector('.editor-sync-status');
        const local = { sheet: 'Sheet1', address: 'A1', value: 'local' };
        const offlineEdit = { sheet: 'Sheet1', address: 'C1', value: 'offline edit' };
        const firstPost = { method: 'POST', token: 'token-1', body: { version: 'v1', changes: [local] } };
        const posts = () => editor.requests.filter(request => request.method === 'POST');

        editor.edit('A1', 'local');
        await editor.advance(1500);
        assert.deepEqual(editor.methods(), delayRead ? ['GET', 'POST', 'GET'] : ['GET', 'POST']);
        assert.deepEqual(posts(), [firstPost]);
        editor.connection(false);
        editor.edit('C1', 'offline edit');
        editor.reportPeerVersion(latest.version);
        editor.connection(true);
        await setImmediate();
        assert.match(syncStatus.textContent, /use save/i);

        delayed.resolve(delayRead ? Response.json(latest) : conflict());
        await setImmediate();
        await editor.advance(1500);
        assert.deepEqual(posts(), [firstPost]);
        assert.match(syncStatus.textContent, /use save/i);
        assert.equal(editor.element('cell-A1').textContent, 'local');
        assert.equal(editor.element('cell-B1').textContent, 'before');
        assert.equal(editor.element('cell-C1').textContent, 'offline edit');

        const saveButton = editor.element('save');
        assert.equal(saveButton.disabled, false);
        saveButton.click();
        await setImmediate();
        assert.deepEqual(posts(), [firstPost, {
            method: 'POST', token: 'token-1', body: { version: 'v1', changes: [local, offlineEdit] },
        }, {
            method: 'POST', token: 'token-2', body: { version: 'v2', changes: [local, offlineEdit] },
        }]);
        assert.equal(editor.status(), 'Saved');
        assert.doesNotMatch(syncStatus.textContent, /use save/i);
        assert.equal(editor.element('cell-A1').textContent, 'local');
        assert.equal(editor.element('cell-B1').textContent, 'peer');
        assert.equal(editor.element('cell-C1').textContent, 'offline edit');
    });
}

test('a second reconnect hold requires another explicit Save after a delayed successful retry', async t => {
    const delayed = Promise.withResolvers();
    const latest = scoped(fresh);
    const committed = scoped(saved);
    const peer = scoped(view(4, [sheet('Sheet1', [cell('A1', 'local'), cell('B1', 'peer again')])]));
    const merged = scoped(view(5, [sheet('Sheet1', [...peer.sheets[0].cells, cell('C1', 'offline edit')])]));
    let server = scoped(base);
    const editor = await openWorkbookWithResponder(t, server, request => {
        if (request.method === 'GET') return server;
        if (request.body.version !== server.version) return conflict;
        if (server === latest) {
            server = committed;
            return () => delayed.promise;
        }
        assert.equal(server, peer);
        server = merged;
        return server;
    });
    const syncStatus = editor.value.ownerDocument.querySelector('.editor-sync-status');
    const saveButton = editor.element('save');
    const posts = () => editor.requests.filter(request => request.method === 'POST');
    const local = { sheet: 'Sheet1', address: 'A1', value: 'local' };
    const offlineEdit = { sheet: 'Sheet1', address: 'C1', value: 'offline edit' };
    const firstSavePosts = [
        { method: 'POST', token: 'token-1', body: { version: 'v1', changes: [local] } },
        { method: 'POST', token: 'token-2', body: { version: 'v2', changes: [local] } },
    ];

    editor.connection(false);
    editor.edit('A1', 'local');
    server = latest;
    editor.reportPeerVersion(server.version);
    editor.connection(true);
    await setImmediate();
    assert.match(syncStatus.textContent, /use save/i);
    assert.deepEqual(editor.methods(), ['GET']);

    saveButton.click();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    assert.deepEqual(posts(), firstSavePosts);
    assert.equal(server, committed);

    editor.connection(false);
    editor.edit('C1', 'offline edit');
    server = peer;
    editor.reportPeerVersion(server.version);
    editor.connection(true);
    await setImmediate();
    assert.match(syncStatus.textContent, /use save/i);

    delayed.resolve(Response.json(committed));
    await setImmediate();
    assert.deepEqual(posts(), firstSavePosts, 'the first Save must not post the second offline edit');
    await editor.advance(1500);
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    assert.match(syncStatus.textContent, /use save/i);
    assert.equal(editor.status(), 'Unsaved changes');
    assert.equal(editor.element('cell-C1').textContent, 'offline edit');

    saveButton.click();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST', 'POST', 'GET', 'POST']);
    assert.deepEqual(posts().slice(2), [
        { method: 'POST', token: 'token-3', body: { version: 'v3', changes: [offlineEdit] } },
        { method: 'POST', token: 'token-4', body: { version: 'v4', changes: [offlineEdit] } },
    ]);
    assert.equal(server, merged);
    assert.equal(editor.status(), 'Saved');
    assert.doesNotMatch(syncStatus.textContent, /use save/i);
    assert.equal(editor.element('cell-A1').textContent, 'local');
    assert.equal(editor.element('cell-B1').textContent, 'peer again');
    assert.equal(editor.element('cell-C1').textContent, 'offline edit');
});

test('the first heartbeat refreshes a workbook granted write access at the same version', async t => {
    const granted = scoped(base);
    const opened = { ...granted, canWrite: false, canEdit: false };
    const editor = await openWorkbook(t, opened, granted);

    assert.equal(editor.presenceRequests.length, 1);
    assert.deepEqual(editor.methods(), ['GET', 'GET']);
    assert.equal(editor.value.readOnly, false);
});

test('a clean peer refresh preserves the sheet, range, grid focus and scroll and clears history', async t => {
    const before = scoped(view(1, [...base.sheets, sheet('Sheet2', [cell('C9', 'before')])]));
    const localSave = scoped(view(2, [sheet('Sheet1', [cell('A1', 'local')]), before.sheets[1]]));
    const peerSave = scoped(view(3, [localSave.sheets[0], sheet('Sheet2', [cell('C9', 'peer')])]));
    const editor = await openWorkbook(t, before, localSave, peerSave);
    editor.edit('A1', 'local');
    editor.save();
    await setImmediate();
    assert.equal(editor.element('undo').disabled, false);

    editor.switchSheet('Sheet2');
    editor.select('C9:D10');
    const grid = editor.element('grid');
    grid.scrollLeft = 126;
    grid.scrollTop = 112;
    editor.reportPeerVersion(peerSave.version);
    await editor.advance(5000);

    assert.deepEqual(editor.presenceRequests.at(-1), {
        path: '/api/workbooks/' + id + '/presence', method: 'POST', token: 'token-2',
    });
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET']);
    assert.ok(editor.readSignals[1] instanceof grid.ownerDocument.defaultView.AbortSignal);
    assert.equal(editor.element('sheets').querySelector('[aria-pressed="true"]').textContent, 'Sheet2');
    assert.equal(editor.element('address').value, 'C9:D10');
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-C9');
    assert.equal(editor.element('cell-D10').getAttribute('aria-selected'), 'true');
    assertSameNode(grid.ownerDocument.activeElement, grid);
    assert.deepEqual([grid.scrollLeft, grid.scrollTop], [126, 112]);
    assert.equal(editor.element('cell-C9').textContent, 'peer');
    assert.equal(editor.value.value, 'peer');
    assert.equal(editor.element('undo').disabled, true);
    assert.equal(editor.element('redo').disabled, true);
    assert.equal(editor.status(), 'Saved');
});

test('a peer refresh restores focus to a worksheet tab when sheets are reordered', async t => {
    const before = scoped(view(1, [...base.sheets, sheet('Sheet2', [])]));
    const peerSave = scoped(view(2, [before.sheets[1], before.sheets[0]]));
    const editor = await openWorkbook(t, before, peerSave);
    editor.switchSheet('Sheet2');
    const tabs = editor.element('sheets');
    tabs.lastElementChild.focus();
    editor.reportPeerVersion(peerSave.version);
    await editor.advance(5000);

    assert.equal(tabs.firstElementChild.textContent, 'Sheet2');
    assert.equal(tabs.firstElementChild.getAttribute('aria-pressed'), 'true');
    assertSameNode(tabs.ownerDocument.activeElement, tabs.firstElementChild);
    assert.deepEqual(editor.methods(), ['GET', 'GET']);
});

test('a peer version change leaves committed local edits pending', async t => {
    const editor = await openWorkbook(t, scoped(base), scoped(fresh));
    await editor.advance(4999);
    const previousPolls = editor.presenceRequests.length;
    editor.edit('A1', 'local');
    editor.reportPeerVersion(fresh.version);
    await editor.advance(1);

    assert.equal(editor.presenceRequests.length, previousPolls + 1);
    assert.deepEqual(editor.methods(), ['GET']);
    assert.equal(editor.element('cell-A1').textContent, 'local');
    assert.equal(editor.element('cell-B1').textContent, 'before');
    assert.equal(editor.status(), 'Unsaved changes');
});

for (const draft of [null, 'open draft']) {
    test('a peer refresh leaves ' + (draft ? 'an in-flight value bar draft' : 'a newly opened value bar') + ' intact', async t => {
        const get = Promise.withResolvers();
        const editor = await openWorkbook(t, scoped(base), () => get.promise);
        editor.reportPeerVersion(fresh.version);
        await editor.advance(5000);
        assert.deepEqual(editor.methods(), ['GET', 'GET']);

        if (draft) editor.edit('B1', draft, { draft: true });
        else {
            editor.select('B1');
            editor.value.focus();
        }
        get.resolve(Response.json(scoped(fresh)));
        await setImmediate();

        assertSameNode(editor.value.ownerDocument.activeElement, editor.value);
        assert.equal(editor.value.value, draft ?? 'before');
        assert.equal(editor.element('cell-B1').textContent, 'before');
        assert.equal(editor.status(), draft ? 'Unsaved changes' : 'Saved');
        assert.deepEqual(editor.methods(), ['GET', 'GET']);
    });
}
