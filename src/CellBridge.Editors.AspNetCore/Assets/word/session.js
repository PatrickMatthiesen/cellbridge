import { EditorView } from '../word-engine.js';

// A document has one body view. Table cells and suggestion drafts keep their own history.
export let view;

export function mountBodyView(parent, options) {
    view = new EditorView(parent, options);
}

export const sync = {
    saving: false,
    reconciling: false,
    autosaved: false,
    peerRefreshPending: false,
    writeAccessUnconfirmed: false,
    failure: undefined,
    recoveryParagraphs: undefined,
    uncertainDocument: undefined,
};

export let session;

export function startSession({ dirty, save, recovery, downloadVersion }) {
    session = window.CellBridgeSession({ dirty, save, recovery, downloadVersion });
}
