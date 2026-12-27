import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { runInNewContext } from 'node:vm';

const script = await readFile(new URL('../../src/CellBridge.WebDemo/wwwroot/js/library-history.js', import.meta.url), 'utf8');

function row(revision) {
    const check = {
        hidden: true,
        setAttribute() {},
        removeAttribute() {},
        addEventListener(event, listener) {
            assert.equal(event, 'click');
            this.click = listener;
        },
    };
    const download = { hidden: false, href: `https://test.local/office/_cellbridge/history/resource/1/${revision}` };
    const status = { textContent: '' };
    return {
        check, download, status,
        querySelector(selector) {
            return { button: check, 'a[download]': download, '[role="status"]': status }[selector];
        },
    };
}

test('only an explicit selection checks one revision and successful checks reveal its link', async () => {
    const rows = [row(3), row(2), row(1)];
    const calls = [];
    const { promise, resolve } = Promise.withResolvers();
    runInNewContext(script, {
        AbortSignal,
        document: { querySelectorAll: () => rows },
        fetch: (url, options) => {
            calls.push([url, options.method, options.mode]);
            return promise;
        },
    });
    assert.deepEqual(calls, []);
    assert.ok(rows.every(({ check, download }) => !check.hidden && download.hidden));

    const checking = rows[1].check.click();
    await rows[0].check.click();
    assert.deepEqual(calls, [[rows[1].download.href, 'HEAD', 'same-origin']]);
    resolve({ status: 200 });
    await checking;
    assert.deepEqual(rows.map(({ download }) => download.hidden), [true, false, true]);
});

for (const [status, message] of [
    [409, /incomplete.*older revision/],
    [422, /cannot be exported.*older revision/],
    [404, /unavailable/],
]) {
    test(`status ${status} shows guidance and keeps the download hidden`, async () => {
        const selected = row(1);
        runInNewContext(script, {
            AbortSignal,
            document: { querySelectorAll: () => [selected] },
            fetch: async () => ({ status }),
        });
        await selected.check.click();
        assert.match(selected.status.textContent, message);
        assert.equal(selected.download.hidden, true);
    });
}
