import { controls } from '../controls.js';
import { session, sync } from '../session.js';

export function showNotice(message = '', { retry = false, copy = false } = {}) {
    if (session.recoveryMessage) {
        message = message ? session.recoveryMessage + ' ' + message : session.recoveryMessage;
        retry = false;
        copy = true;
    }
    controls.notice.hidden = !message;
    if (controls.noticeText.textContent !== message) controls.noticeText.textContent = message;
    controls.retry.hidden = !retry;
    controls.copy.hidden = !copy;
}

export function showProtectedNotice() {
    if (!sync.failure) showNotice('This selection includes a read-only block. Edit the text on either side separately.');
}

export function setStatus(state, message) {
    controls.status.dataset.state = state;
    if (controls.status.textContent !== message) controls.status.textContent = message;
}
