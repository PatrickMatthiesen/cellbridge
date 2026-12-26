import { drafts, editing, writeBlocked } from '../access.js';
import { authoring, objectMenuId, objects, tableActions } from '../controls.js';
import { referenceTitles } from '../document/preview.js';
import { model } from '../document/sources.js';
import { view } from '../session.js';
import { directTableAction, tableActionLabel, tableStructureActions, unavailableTableActions } from '../tables/layout.js';
import { addTableParagraph } from '../tables/navigation.js';
import { resizeTable } from '../tables/resize.js';
import {
    authoringCell, canResizeCell, selectedTableCell, selectTableCell, tableCellTarget,
} from '../tables/selection.js';
import { openReference } from './contents.js';
import { canRemovePicture } from './controls.js';
import { openObjectEdit } from './editor.js';
import { openAuthoring } from './insert.js';
import { objectProjection, sameObjectLayout } from './target.js';

export function openObjectMenu(node, event) {
    const menu = window.CellBridgeMenu;
    const element = event.target;
    if (!menu || !editing.canEdit || writeBlocked() || drafts.object || view.composing || event.defaultPrevented ||
        !(element instanceof Element) || element.isContentEditable ||
        element.closest('a, [data-word-link], [inert], input, textarea, select') ||
        document.getSelection()?.toString()) return;

    const context = objectCommands(node, element);
    if (context) menu.open({ ...context, event, id: objectMenuId });
}

export function objectCommands(node, element, forRibbon = false) {
    const reference = element.closest('[data-word-reference]');
    if (reference) {
        const kind = reference.dataset.wordReference;
        const items = [referenceAction(node, reference)];
        if (kind === 'entry') items.push({ label: 'Manage table of contents', submenu: true,
            run: () => openReference(reference, node, 'contents') });
        return { anchor: reference, label: 'References', items };
    }
    const picture = element.closest('img');
    if (picture && picture.dataset.objectEdit !== 'picture') return;
    const cell = authoringCell(element);
    const clickedCell = element.closest('td, th');
    const paragraph = element.closest('p, h1, h2, h3, blockquote');
    const textInCell = clickedCell?.closest('table') === element.closest('table')
        ? clickedCell?.querySelector(':scope > [data-object-edit="text"]') : null;
    const text = paragraph ? paragraph.closest('[data-object-edit="text"]') : textInCell;
    const anchor = picture || (paragraph && text) || cell || text;
    if (!anchor || !view.dom.contains(anchor)) return;
    const { key, layout } = node.attrs;
    if (!sameObjectLayout(layout, model.sourceByKey.get(key))) return;
    const revision = model.revision;
    const run = command => () => {
        if (revision !== model.revision || !view.dom.contains(anchor) ||
            !editing.canEdit || writeBlocked() || drafts.object || view.composing) return;
        if (cell) selectTableCell(node, cell);
        command();
    };

    const items = [];
    if (picture) {
        items.push({ id: 'word-picture-properties', label: 'Picture properties', submenu: true,
            aliases: 'image resize dimensions alt text rename alignment',
            run: run(() => openObjectEdit(node, picture)) });
        items.push({ id: 'word-replace-picture', label: 'Replace picture', aliases: 'change image photo', run: run(() => {
            openObjectEdit(node, picture);
            if (drafts.object?.trigger !== picture) return;
            authoring.file.focus();
            authoring.file.click();
        }) });
        if (forRibbon) {
            const tableParagraph = picture.hasAttribute('data-table-paragraph') ? Number(picture.dataset.tableParagraph) : undefined;
            const image = objectProjection(layout, 'picture', tableParagraph);
            if (!image) return;
            const property = (id, field, enabled = true) => items.push({
                id: 'word-' + id, disabled: !enabled, submenu: true,
                run: run(() => {
                    if (!enabled) return;
                    openObjectEdit(node, picture);
                    if (drafts.object?.trigger !== picture) return;
                    if (field === objects.remove) field.click();
                    else {
                        field.focus();
                        field.select?.();
                    }
                }),
            });
            property('picture-resize-command', objects.width);
            property('picture-alt-command', objects.alt);
            property('picture-name', objects.name, image.canEditName === true);
            property('picture-align', objects.alignment, image.canEditAlignment === true);
            property('remove-picture', objects.remove, canRemovePicture({ kind: 'picture', picture: image, tableParagraph }));
        }
    } else {
        if (text) items.push({ id: 'word-edit-cell', label: 'Edit cell text', aliases: 'table', run: run(() => openObjectEdit(node, text)) });
        if (text && cell) items.push(null);
        if (cell) {
            const showLayout = action => {
                if (selectedTableCell?.cell === cell) openAuthoring('layout', cell, action);
            };
            const unavailable = unavailableTableActions(tableCellTarget(node, cell));
            const actions = forRibbon ? tableActions.keys() : tableStructureActions;
            for (const action of actions) {
                const label = tableActionLabel(action);
                const aliases = label.replace('Insert', 'Add').replace('Delete', 'Remove').replace('fill', 'shading background') +
                    (action === 'rowCantSplit' ? ' allow split break across pages' : action === 'cellMargins' ? ' padding' : '');
                items.push({ id: 'word-table-' + action, label, aliases: 'table ' + aliases, submenu: !directTableAction(action),
                    destructive: action.startsWith('delete'), title: unavailable[action] || undefined,
                    disabled: Boolean(unavailable[action]), reason: unavailable[action] || undefined,
                    run: run(() => showLayout(action)) });
            }
            for (const column of [true, false]) {
                if (canResizeCell(cell, column)) items.push({
                    id: column ? 'word-fit-column' : 'word-fit-row', aliases: 'table auto fit resize',
                    label: column ? 'AutoFit column' : 'AutoFit row',
                    run: run(() => resizeTable(node, cell, column)),
                });
            }
            if (!forRibbon) items.push(null, { label: 'Table layout', run: run(() => showLayout()) });
        }
        if (node.attrs.layout?.table) {
            const name = element.closest('table table') ? 'outer table' : 'table';
            items.push(null, { id: 'word-paragraph-below-table', label: 'Add paragraph below ' + name,
                aliases: 'insert text after table', run: run(() => addTableParagraph(node, 'down')) });
        }
    }
    return { anchor, label: picture ? 'Picture' : 'Table cell', items };
}

export function referenceAction(node, anchor) {
    const kind = anchor.dataset.wordReference;
    const aliases = { entry: 'toc table of contents page number pageref link target',
        caption: 'figure label sequence seq' };
    return {
        id: 'word-edit-' + kind, label: referenceTitles[kind], aliases: aliases[kind], submenu: kind !== 'caption', icon: 'edit',
        run: () => openReference(anchor, node, kind),
    };
}
