import { worksheetDialogOpen } from './actions.js';
import { rangeLabel } from './addresses.js';
import { element, grid } from './elements.js';
import { finishEdit } from './formulas.js';
import { bounds, hasVisibleSelection } from './geometry.js';
import { printPages } from './print-pages.js';
import { edits, model } from './state.js';

function createPreview(direct) {
    const preview = document.createElement('dialog');
    preview.id = 'print-preview';
    preview.setAttribute('aria-label', 'Print preview');
    preview.innerHTML = `
        <div class="print-toolbar">
            <div class="print-heading">
                <button type="button" id="print-back" title="Back to worksheet (Esc)">← Back</button>
                <h2>Print preview</h2>
                <button type="button" id="print-confirm">Print</button>
            </div>
            <div class="print-settings">
                <label>Print range
                    <select id="print-scope">
                        <option value="sheet">Active sheet</option>
                        <option value="selection">Selection</option>
                    </select>
                </label>
                <label>Orientation
                    <select id="print-orientation">
                        <option value="portrait">Portrait</option>
                        <option value="landscape">Landscape</option>
                    </select>
                </label>
                <label>Scaling
                    <select id="print-scaling">
                        <option value="auto">Automatic</option>
                        <option value="width">Fit to width</option>
                        <option value="actual">Actual size</option>
                    </select>
                </label>
                <span id="print-status" role="status"></span>
            </div>
        </div>
        <div id="print-pages" tabindex="0" role="region" aria-label="Worksheet pages"></div>`;
    preview.classList.toggle('print-direct', direct);
    document.body.append(preview);
    const pages = element('print-pages');
    const scope = element('print-scope');
    const confirm = element('print-confirm');
    const selection = bounds();
    scope.options[1].disabled = !hasVisibleSelection();
    scope.options[1].textContent = 'Selection · ' + rangeLabel(selection);

    function render() {
        const landscape = element('print-orientation').value === 'landscape';
        preview.classList.toggle('print-landscape', landscape);
        const range = scope.value === 'selection' ? selection : undefined;
        const error = printPages(pages, range, landscape, element('print-scaling').value);
        const count = pages.childElementCount;
        confirm.disabled = Boolean(error);
        const calculation = edits.calculation;
        const hint = !calculation || calculation.sheets?.has(model.sheet.name) ? ''
            : calculation.state === 'pending' ? 'Updating formulas…' : 'Some formula results may be out of date.';
        element('print-status').textContent = [model.sheet.name, 'A4', count + (count === 1 ? ' page' : ' pages'), hint]
            .filter(Boolean).join(' · ');
        if (error) pages.textContent = error;
        pages.scrollTop = 0;
    }
    render();
    if (direct) {
        preview.open = true;
        return;
    }

    const background = [...document.body.children].filter(node => node !== preview && !node.hasAttribute('inert'));
    for (const node of background) node.setAttribute('inert', '');
    if (preview.showModal) preview.showModal();
    else preview.open = true;

    function fitPreview() {
        const paperWidth = preview.classList.contains('print-landscape') ? 297 : 210;
        const scale = (pages.clientWidth - 32) / (paperWidth * 96 / 25.4);
        pages.style.setProperty('--preview-scale', Math.min(1, Math.max(0.1, scale)));
    }
    fitPreview();
    const observer = new ResizeObserver(fitPreview);
    observer.observe(pages);
    // Finishing an edit can start a calculation just before opening preview.
    // Redraw once when the editor receives its results, without another request.
    const calculation = new MutationObserver(() => {
        if (edits.calculation?.state === 'pending') return;
        calculation.disconnect();
        const scroll = pages.scrollTop;
        render();
        pages.scrollTop = scroll;
    });
    if (edits.calculation?.state === 'pending') {
        for (const status of document.querySelectorAll('.calculation-status')) calculation.observe(status, { childList: true });
    }
    preview.addEventListener('change', () => {
        render();
        fitPreview();
    });
    function closePreview() {
        observer.disconnect();
        calculation.disconnect();
        if (preview.open) preview.close?.();
        preview.remove();
        for (const node of background) node.removeAttribute('inert');
        grid.focus({ preventScroll: true });
    }
    element('print-back').addEventListener('click', closePreview);
    preview.addEventListener('cancel', event => {
        event.preventDefault();
        closePreview();
    });
    confirm.addEventListener('click', () => window.print());
    element('print-back').focus({ preventScroll: true });
}

export function bindPrint() {
    const button = element('print');
    button.addEventListener('click', () => {
        if (!model.sheet || worksheetDialogOpen() || element('print-preview') || !finishEdit()) return;
        createPreview(false);
    });
    document.addEventListener('keydown', event => {
        if (event.isComposing || event.defaultPrevented) return;
        const preview = element('print-preview');
        const shortcut = (event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey && event.key.toLowerCase() === 'p';
        if (shortcut || preview && event.key === 'Escape') {
            event.preventDefault();
            if (!event.repeat) {
                if (!preview) button.click();
                else element(shortcut ? 'print-confirm' : 'print-back').click();
            }
        } else if (!preview) return;
        // Don't allow workbook shortcuts to change cells while previewing.
        event.stopPropagation();
    }, true);

    window.addEventListener('beforeprint', () => {
        if (model.sheet && !element('print-preview')) createPreview(true);
    });
    window.addEventListener('afterprint', () => document.querySelector('#print-preview.print-direct')?.remove());
}
