import { byId, canvas, presentButton } from './dom.js';
import { model, saveState } from './state.js';

export function createSlideShow({ finder, selectSlide, thumbnailRail, updateControls }) {
    function present() {
        if (saveState.authoring) return;
        finder.closeFind(false);
        model.presenting = true;
        document.body.classList.add('presenting');
        selectSlide(model.index);
        updateControls();
        canvas.focus({ preventScroll: true });
        document.documentElement.requestFullscreen?.()?.catch(() => {});
    }

    function exitPresentation() {
        model.presenting = false;
        document.body.classList.remove('presenting');
        if (document.fullscreenElement) document.exitFullscreen()?.catch(() => {});
        selectSlide(model.index);
        updateControls();
        thumbnailRail.revealThumbnail();
        presentButton.focus({ preventScroll: true });
    }

    document.addEventListener('fullscreenchange', () => {
        if (model.presenting && !document.fullscreenElement) exitPresentation();
    });

    presentButton.addEventListener('click', present);
    byId('exit').addEventListener('click', exitPresentation);

    return { present, exitPresentation };
}
