import { tableLayouts } from '../../word-tables.js';
import { alignments, lists, styleTags, validLineSpacing, validParagraphSettings, validRun } from '../document/format.js';
import { model } from '../document/sources.js';
import { sync } from '../session.js';

const MAX_REQUEST_BYTES = 2 * 1024 * 1024;
const requestEncoder = new TextEncoder();
const api = document.body.dataset.apiUrl;

export const readOnlySaveMessage = 'Editing access changed. Use Save when access is restored, or copy your unsaved edits.';

function parseResponse(data) {
    if (!data || typeof data.name !== 'string' || typeof data.canEdit !== 'boolean' ||
        typeof data.csrfToken !== 'string' || (typeof data.version !== 'string' && !Number.isSafeInteger(data.version)) ||
        (data.history != null && (typeof data.history !== 'string' || !data.history)) ||
        (data.presenceScope != null && typeof data.presenceScope !== 'string') ||
        (data.layout?.useBasicStyles != null && typeof data.layout.useBasicStyles !== 'boolean') ||
        !Array.isArray(data.paragraphs)) {
        throw new Error('The server returned an invalid document.');
    }
    let lastSource = -1;
    for (const paragraph of data.paragraphs) {
        if (!paragraph || !Object.hasOwn(styleTags, paragraph.style) || !alignments.has(paragraph.align) ||
            typeof paragraph.readOnly !== 'boolean' || !Array.isArray(paragraph.runs) ||
            paragraph.runs.some(run => !validRun(run)) ||
            (paragraph.list != null && !lists.has(paragraph.list)) ||
            !validLineSpacing(paragraph) ||
            !validParagraphSettings(paragraph.settings) ||
            (paragraph.settingLocks != null && (!Number.isInteger(paragraph.settingLocks) ||
                paragraph.settingLocks < 0 || paragraph.settingLocks > 63)) ||
            (paragraph.readOnlyReason != null && typeof paragraph.readOnlyReason !== 'string') ||
            (paragraph.source !== null && (!Number.isSafeInteger(paragraph.source) || paragraph.source <= lastSource))) {
            throw new Error('The server returned an invalid document block.');
        }
        if (paragraph.source !== null) lastSource = paragraph.source;
    }
    for (const list of [data.revisions ?? [], data.comments ?? []]) {
        if (!Array.isArray(list) || list.some(item => !item || typeof item.id !== 'string' ||
            !Number.isSafeInteger(item.source) || !Number.isSafeInteger(item.start) || item.start < 0 ||
            !Number.isSafeInteger(item.length) || item.length < 0 || typeof item.text !== 'string')) {
            throw new Error('The server returned invalid review details.');
        }
    }
    return data;
}

function* revisionPictures(layout) {
    for (const block of layout?.blocks ?? []) {
        if (block.picture) yield block.picture;
        for (const table of tableLayouts(block.table))
        for (const row of table.rows) {
            for (const cell of row.cells) {
                for (const paragraph of cell.paragraphs) {
                    if (paragraph.picture) yield paragraph.picture;
                }
            }
        }
    }
}

function restoreRevisionPictures(data, revision, digest) {
    const invalid = () => new Error('The server returned invalid document pictures.');
    if (!digest || data.imageDigest !== digest) throw invalid();
    const previous = Array.from(revisionPictures(revision.layout), picture => picture.dataUrl);
    const pictures = Array.from(revisionPictures(data.layout));
    if (!previous.length || pictures.length !== previous.length || pictures.some((picture, index) =>
        picture.dataUrl !== '' || typeof previous[index] !== 'string' || !previous[index])) throw invalid();
    pictures.forEach((picture, index) => { picture.dataUrl = previous[index]; });
}

export async function request(options, revision = model.revision) {
    const headers = { Accept: 'application/json', ...options?.headers };
    const digest = revision?.imageDigest;
    if (typeof digest === 'string' && /^[A-Fa-f0-9]{64}$/.test(digest)) {
        headers['X-CellBridge-Image-Digest'] = digest;
    }
    const response = await fetch(api, {
        cache: 'no-store', credentials: 'same-origin', ...options, headers,
        redirect: options?.method === 'POST' ? 'manual' : 'follow',
    });
    const result = await response.json().catch(() => null);
    if (response.ok && result !== null) {
        if (result.imagesReused === true) {
            restoreRevisionPictures(result, revision, headers['X-CellBridge-Image-Digest']);
        }
        return parseResponse(result);
    }
    const error = typeof result?.error === 'string' ? result.error : '';
    throw Object.assign(new Error(error || 'The server did not return a document.'), { status: response.status });
}

export async function post(writer, change, revision = model.revision) {
    if (sync.writeAccessUnconfirmed || revision.canWrite === false) throw new Error(readOnlySaveMessage);
    const body = JSON.stringify({ version: revision.version, history: revision.history ?? undefined, ...change });
    if (requestEncoder.encode(body).length > MAX_REQUEST_BYTES) {
        throw new Error('This document exceeds the 2 MiB browser save limit.');
    }
    const headers = { 'Content-Type': 'application/json', 'X-CellBridge-CSRF': revision.csrfToken };
    return writer.post(() => request({ method: 'POST', headers, body }, revision));
}
