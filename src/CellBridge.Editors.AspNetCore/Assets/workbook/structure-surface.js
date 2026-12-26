import { element, inspector, structureDialog } from './elements.js';
import { authoring } from './state.js';

// Dialogs and the inspector have separate, permanent forms. Both use the same
// selection checks, draft tracking and version-checked structural save.
function surface(container, prefix) {
    const control = name => element(prefix + '-' + name);
    const form = control('form');
    return {
        container, form, heading: control('heading'), selection: control('selection'),
        help: control('help'), review: control('review'), message: control('message'),
        cancel: control('cancel'), apply: control('apply'),
        fields: [...form.querySelectorAll('[data-commands]')],
        inputs: [...form.querySelectorAll('[data-commands] :is(input, select, textarea)[name]')]
    };
}

export const dialogSurface = surface(structureDialog, 'structure');
export const inspectorSurface = surface(inspector, 'inspector');
const inspectorCommands = new Set(inspectorSurface.fields.flatMap(field => field.dataset.commands.split(' ')));

export function structureSurface() {
    return inspectorCommands.has(authoring.target?.kind) ? inspectorSurface : dialogSurface;
}

export function closeStructure() {
    if (inspector.hidden) {
        structureDialog.close();
        return;
    }
    inspector.hidden = true;
    inspector.dispatchEvent(new Event('close'));
}
