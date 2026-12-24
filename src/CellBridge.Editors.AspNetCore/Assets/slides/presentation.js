import { byId, canvas, presentButton } from './dom.js';
import { busy } from './guards.js';
import { openPresenter } from './presenter.js';
import { model, saveState } from './state.js';
import { objectMessage } from './status.js';

export function createSlideShow({ finder, selectSlide, thumbnailRail, updateControls, renderer }) {
    const presenterButton = byId('presenter-view');
    let presenter;

    function start() {
        finder.closeFind(false);
        model.presenting = true;
        document.body.classList.add('presenting');
        selectSlide(model.index);
        updateControls();
        canvas.focus({ preventScroll: true });
    }

    function present() {
        if (model.presenting || saveState.authoring) return;
        start();
        document.documentElement.requestFullscreen?.()?.catch(() => {});
    }

    function presenterView() {
        if (model.presenting || presenterButton.disabled) return;
        if (busy(false)) {
            objectMessage('Finish the current edit or save before opening Presenter view.', true);
            return;
        }
        // Open directly from the user gesture, before changing the editor or its selection.
        presenter = openPresenter({ renderer, selectSlide, exitPresentation });
        if (!presenter) {
            objectMessage('Could not open the audience window. Allow pop-ups and try Presenter view again.', true);
            return;
        }
        objectMessage('');
        start();
    }

    function exitPresentation() {
        if (!model.presenting) return;
        model.presenting = false;
        document.body.classList.remove('presenting');
        const trigger = presenter ? presenterButton : presentButton;
        if (presenter) {
            presenter.close();
            presenter = undefined;
        } else if (document.fullscreenElement) document.exitFullscreen()?.catch(() => {});
        selectSlide(model.index);
        updateControls();
        thumbnailRail.revealThumbnail();
        trigger.focus({ preventScroll: true });
    }

    document.addEventListener('fullscreenchange', () => {
        if (model.presenting && !presenter && !document.fullscreenElement) exitPresentation();
    });

    presenterButton.addEventListener('click', presenterView);
    presentButton.addEventListener('click', present);
    byId('exit').addEventListener('click', exitPresentation);

    return { present, exitPresentation };
}
