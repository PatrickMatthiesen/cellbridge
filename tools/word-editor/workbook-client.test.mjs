import assert from 'node:assert/strict';
import { test } from 'node:test';
import '../../src/CellBridge.Editors.AspNetCore/Assets/workbook-client.js';

const id = '19e24826-d120-4747-9e4b-c67676760c17';
const blank = (address, fields) => ({
    address, value: '', formula: null, calculated: false, rawType: 'blank', readOnly: false, ...fields
});
const sheet = (name, cells) => ({ name, cells });
const view = sheets => ({ name: 'Workbook', version: 'v1', canWrite: true, canEdit: true, csrfToken: 'token', sheets });

test('Read and save expand blank runs without changing cell styles, permissions, or values', async t => {
    const scalar = { ...blank('AD1'), value: '12', rawType: 'number' };
    const editable = blank('Y1', { format: 0, appearanceId: 7 });
    const locked = blank('DV2', { format: { italic: true }, appearanceId: 8, readOnly: true });
    const cells = [{ ...editable, repeat: 5 }, scalar, { ...locked, repeat: 3 }];
    const methods = [];
    t.mock.method(globalThis, 'fetch', async (_, request) => {
        methods.push(request.method);
        return Response.json(view([{ ...sheet('Inputs', cells), cellFormats: [{ bold: true }] }]));
    });
    const client = new WorkbookClient(id);
    for (const result of [await client.read(), await client.save('v1', [], 'token')]) {
        const [inputs] = result.sheets;
        assert.deepEqual(inputs.cells, [
            ...['Y1', 'Z1', 'AA1', 'AB1', 'AC1'].map(address => ({ ...editable, address })),
            scalar,
            ...['DV2', 'DW2', 'DX2'].map(address => ({ ...locked, address }))
        ]);
        assert.deepEqual(inputs.cellFormats, [{ bold: true }]);
    }
    assert.deepEqual(methods, ['GET', 'POST']);
});

test('WorkbookClient reports opaque and HTTP redirects on a save', async t => {
    let response;
    t.mock.method(globalThis, 'fetch', async (_, request) => {
        assert.equal(request.method, 'POST');
        assert.equal(request.redirect, 'manual');
        return response;
    });
    const client = new WorkbookClient(id);
    for (const redirect of [
        Object.defineProperty(Response.error(), 'type', { value: 'opaqueredirect' }),
        Response.redirect('https://cellbridge.test/sign-in', 307),
    ]) {
        response = redirect;
        await assert.rejects(client.save('v1', [], 'token'), {
            status: redirect.status,
            message: 'The workbook save request was redirected.',
        });
    }
});

test('WorkbookClient rejects invalid blank runs', async t => {
    let response;
    t.mock.method(globalThis, 'fetch', async () => Response.json(view([sheet('Inputs', [response])])));
    const client = new WorkbookClient(id);
    for (const cell of [
        blank('A1', { repeat: 1 }),
        blank('A1', { repeat: 2.5 }),
        blank('A1', { repeat: 129 }),
        blank('A1', { repeat: null }),
        blank('DX2', { repeat: 2 }),
        blank('A10001', { repeat: 2 }),
        blank('a1', { repeat: 2 }),
        blank('A1', { repeat: 2, value: '4' }),
        blank('A1', { repeat: 2, rawType: 'number' }),
        blank('A1', { repeat: 2, formula: '=1', calculated: true, resultType: 'number' })
    ]) {
        response = cell;
        await assert.rejects(client.read(), { status: 200, message: 'The server did not return a workbook.' });
    }
});

test('WorkbookClient caps expanded cells across worksheets', async t => {
    const cells = Array.from({ length: 1_000 }, (_, index) => blank('A' + (index + 1), { repeat: 128 }));
    t.mock.method(globalThis, 'fetch', async () => Response.json(view([sheet('First', cells), sheet('Second', cells)])));
    await assert.rejects(new WorkbookClient(id).read(), { status: 200, message: 'The server did not return a workbook.' });
});
