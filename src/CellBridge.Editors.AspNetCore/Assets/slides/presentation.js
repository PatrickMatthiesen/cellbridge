import { byId, canvas, presentButton } from './dom.js';
import { busy } from './guards.js';
import { ribbonAnchor } from './menus.js';
import { openPresenter } from './presenter.js';
import { drafts, model, saveState } from './state.js';
import { objectMessage } from './status.js';

export function createSlideShow({ finder, selectSlide, thumbnailRail, updateControls, renderer }) {
    const presenterButton = byId('presenter-view');
    const firstButton = byId('present-first');
    const printSlides = byId('print-slides');
    let presenter;
    let returnTarget;

    function start(trigger, number = model.index) {
        returnTarget = trigger;
        finder.closeFind(false);
        model.presenting = true;
        document.body.classList.add('presenting');
        selectSlide(number);
        updateControls();
        canvas.focus({ preventScroll: true });
    }

    function present(fromStart = false) {
        if (model.presenting || saveState.authoring || presentButton.disabled) return;
        if (drafts.chart) return objectMessage('Apply or cancel the chart edit before presenting.', true);
        start(fromStart ? firstButton : ribbonAnchor(presentButton), fromStart ? 0 : model.index);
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
        start(presenterButton);
    }

    function exitPresentation() {
        if (!model.presenting) return;
        model.presenting = false;
        document.body.classList.remove('presenting');
        if (presenter) {
            presenter.close();
            presenter = undefined;
        } else if (document.fullscreenElement) document.exitFullscreen()?.catch(() => {});
        selectSlide(model.index);
        updateControls();
        thumbnailRail.revealThumbnail();
        returnTarget.focus({ preventScroll: true });
    }

    document.addEventListener('fullscreenchange', () => {
        if (model.presenting && !presenter && !document.fullscreenElement) exitPresentation();
    });

    // Print the current model, including off-screen slides. Keep private notes,
    // editing controls and selection state out of the print document.
    window.addEventListener('beforeprint', () => {
        printSlides.replaceChildren();
        for (const slide of model.deck?.slides ?? []) {
            const page = document.createElement('div');
            const paper = document.createElement('div');
            paper.className = 'slide';
            renderer.render(paper, slide, false, true);
            page.append(paper);
            printSlides.append(page);
        }
    });
    window.addEventListener('afterprint', () => printSlides.replaceChildren());
    byId('print').addEventListener('click', () => window.print());
    presenterButton.addEventListener('click', presenterView);
    presentButton.addEventListener('click', () => present());
    firstButton.addEventListener('click', () => present(true));
    byId('exit').addEventListener('click', exitPresentation);

    return { present, exitPresentation };
}
