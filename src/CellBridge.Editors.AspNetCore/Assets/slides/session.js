import { dirty, model } from './state.js';

export let session;

export function startSession(save, recovery) {
    session = window.CellBridgeSession({
        dirty, save, recovery,
        downloadVersion: () => model.version,
    });
}
