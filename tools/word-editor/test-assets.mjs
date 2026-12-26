import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const bundles = new Map();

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
export function closeAfterTest(t, window, unexpectedRequests) {
    t.after(() => {
        window.close();
        window = undefined;
        if (unexpectedRequests) assert.deepEqual(unexpectedRequests, []);
    });
}
