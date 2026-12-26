import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const bundles = new Map();

function isDomNode(value) {
    return Boolean(value && typeof value === 'object'
        && typeof value.nodeType === 'number' && typeof value.nodeName === 'string');
}

function describeNode(value) {
    if (!isDomNode(value)) return value == null ? String(value) : typeof value;
    return value.id ? `${value.nodeName}#${value.id}` : value.nodeName;
}

export function assertSameNode(actual, expected, message) {
    if (actual !== expected) {
        assert.fail(message ?? `Expected ${describeNode(expected)}, got ${describeNode(actual)}`);
    }
}

export function assertNotSameNode(actual, unexpected, message) {
    if (actual === unexpected) assert.fail(message ?? `Unexpected ${describeNode(actual)}`);
}

export function assertNoNode(actual, message) {
    assertSameNode(actual, null, message);
}

// A failed identity assertion can recursively inspect a whole JSDOM realm
// before the test reporter sees the error. Keep this last line of defense
// local to test processes. Preserve Node's argument checks and scalar diffs.
for (const name of ['equal', 'strictEqual', 'notEqual', 'notStrictEqual']) {
    const original = assert[name];
    const compare = name.startsWith('not') ? assertNotSameNode : assertSameNode;
    assert[name] = function (actual, expected, message) {
        if (arguments.length >= 2 && (isDomNode(actual) || isDomNode(expected))) {
            return compare(actual, expected, message);
        }
        return original.apply(this, arguments);
    };
}

export function assertSameNodes(actual, expected, message) {
    const actualList = [...actual];
    const expectedList = [...expected];
    assert.equal(actualList.length, expectedList.length, message);
    for (let i = 0; i < actualList.length; i++) {
        assertSameNode(actualList[i], expectedList[i], message);
    }
}

// jsdom evaluates classic scripts. Compile each editor once per test file from
// source so individual tests can supply the session or chart helpers they use.
export function readAsset(name) {
    const url = new URL(name, assets);
    if (!['editor-session.js', 'editor-version-navigation.js', 'word.js', 'word-workspace.js', 'workbook.js', 'slides.js'].includes(name)) {
        return readFile(url, 'utf8');
    }
    if (!bundles.has(name)) {
        bundles.set(name, build({
            entryPoints: [fileURLToPath(url)], bundle: true, format: 'iife', write: false,
        }).then(({ outputFiles }) => outputFiles[0].text));
    }
    return bundles.get(name);
}

// Node keeps after hooks for the whole file. Isolate the hook from the editor
// fixture's closures and release each jsdom window as soon as its test ends.
export function closeAfterTest(t, window, unexpectedRequests, extra) {
    t.after(() => {
        const resource = extra;
        extra = undefined;
        try {
            if (typeof resource?.destroy === 'function') resource.destroy();
            else resource?.close?.();
        } finally {
            window?.close();
            window = undefined;
        }
        const requests = unexpectedRequests;
        unexpectedRequests = undefined;
        if (requests) assert.deepEqual(requests, []);
    });
}
