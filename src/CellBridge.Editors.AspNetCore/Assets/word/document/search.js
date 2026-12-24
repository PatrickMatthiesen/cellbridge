import { closeHistory, Decoration, DecorationSet, Fragment, Plugin, PluginKey } from '../../word-engine.js';
import { editing } from '../access.js';
import { controls } from '../controls.js';
import { view } from '../session.js';
import { blockText } from './blocks.js';
import { schema } from './schema.js';
import { inlineEdit } from './transactions.js';

export const searchKey = new PluginKey('word-search');

function findMatches(doc, query, edit) {
    if (!query) return [];
    const literal = query.replace(/[.*+?^$(){}|[\]\\]/g, '\\$&');
    const pattern = new RegExp(literal, 'giu');
    const matches = [];
    function findInBlock(block, pos) {
        for (const match of blockText(block).matchAll(pattern)) {
            const offset = match.index;
            const end = offset + match[0].length;
            matches.push(block.isTextblock
                ? { from: pos + 1 + offset, to: pos + 1 + end }
                : { from: pos, to: pos + 1, readOnly: true, offset, end });
        }
    }
    if (edit) findInBlock(edit.after, edit.pos);
    else doc.forEach(findInBlock);
    return matches;
}

function hitDecorations(matches, active, include = () => true) {
    const decorations = [];
    const protectedHits = new Map();
    matches.forEach((match, index) => {
        if (!include(match.from)) return;
        const className = index === active ? 'find-match find-active' : 'find-match';
        if (match.readOnly) {
            if (!protectedHits.has(match.from)) protectedHits.set(match.from, []);
            protectedHits.get(match.from).push({ offset: match.offset, end: match.end, className });
        } else {
            decorations.push(Decoration.inline(match.from, match.to, { class: className }));
        }
    });
    for (const [pos, hits] of protectedHits) decorations.push(Decoration.node(pos, pos + 1, {}, { hits }));
    return decorations;
}

function listMarkers(doc) {
    const decorations = [];
    let number = 0;
    doc.forEach((block, pos) => {
        const list = block.attrs.list;
        number = list === 'ordered' ? number + 1 : 0;
        if (list) decorations.push(Decoration.node(pos, pos + block.nodeSize, {
            'data-marker': number ? number + '.' : '•',
        }));
    });
    return DecorationSet.create(doc, decorations);
}

function mapHit(match, mapping) {
    const from = mapping.map(match.from, 1);
    return from === match.from ? match : { ...match, from, to: match.to + from - match.from };
}

function editedSearchMatches(tr, previous, edit) {
    const matches = [];
    for (const match of previous.matches) {
        if (match.from >= edit.pos) break;
        matches.push(match);
    }
    for (const match of findMatches(tr.doc, previous.query, edit)) matches.push(match);
    const end = edit.pos + edit.before.nodeSize;
    for (const match of previous.matches) {
        if (match.from >= end) matches.push(mapHit(match, tr.mapping));
    }
    return matches;
}

function updateHitDecorations(tr, previous, matches, active, edit) {
    const oldActive = previous.matches[previous.active];
    const nextActive = matches[active];
    const mappedActive = oldActive && mapHit(oldActive, tr.mapping);
    const oldPositions = new Set();
    const newPositions = new Set();
    if (mappedActive?.from !== nextActive?.from || mappedActive?.offset !== nextActive?.offset) {
        if (oldActive) {
            oldPositions.add(oldActive.from);
            newPositions.add(mappedActive.from);
        }
        if (nextActive) {
            oldPositions.add(tr.mapping.invert().map(nextActive.from, 1));
            newPositions.add(nextActive.from);
        }
    }
    const remove = [];
    if (edit) {
        const oldEnd = edit.pos + edit.before.nodeSize;
        for (const decoration of previous.decorations.find(edit.pos, oldEnd)) {
            if (decoration.from >= edit.pos && decoration.from < oldEnd) remove.push(decoration);
        }
        for (const pos of oldPositions) {
            if (pos >= edit.pos && pos < oldEnd) oldPositions.delete(pos);
        }
    }
    for (const pos of oldPositions) {
        for (const decoration of previous.decorations.find(pos, pos)) {
            if (decoration.from === pos) remove.push(decoration);
        }
    }
    const end = edit && edit.pos + edit.after.nodeSize;
    return previous.decorations.remove(remove).map(tr.mapping, tr.doc).add(tr.doc,
        hitDecorations(matches, active, from => newPositions.has(from) || (edit && from >= edit.pos && from < end)));
}

export function searchPlugin(protectedView) {
    return new Plugin({
        key: searchKey,
        state: {
            init: (_, { doc }) => ({
                query: '', matches: [], active: -1, markers: listMarkers(doc), decorations: DecorationSet.empty,
            }),
            apply(tr, previous) {
                const action = tr.getMeta(searchKey);
                if (!action && !tr.docChanged) return previous;
                const edit = tr.docChanged ? inlineEdit(tr) : null;
                if (!action && edit?.textChanged === false) return previous;
                const query = action?.query ?? previous.query;
                const markers = !tr.docChanged || edit?.textChanged === false ? previous.markers
                    : edit ? previous.markers.map(tr.mapping, tr.doc) : listMarkers(tr.doc);
                if (!query) {
                    if (!previous.query && markers === previous.markers) return previous;
                    return { query, matches: [], active: -1, markers, decorations: DecorationSet.empty };
                }
                const rebuild = query !== previous.query || (tr.docChanged && !edit);
                const matches = rebuild ? findMatches(tr.doc, query)
                    : edit?.textChanged ? editedSearchMatches(tr, previous, edit) : previous.matches;
                let active = -1;
                if (matches.length) {
                    if (action?.direction) {
                        active = (previous.active + action.direction + matches.length) % matches.length;
                    } else {
                        const old = previous.matches[previous.active];
                        const from = action?.from ?? (old ? tr.mapping.map(old.from, -1) : tr.selection.from);
                        const offset = action ? 0 : old?.offset ?? 0;
                        active = matches.findIndex(match => match.from > from ||
                            (match.from === from && (match.offset ?? 0) >= offset));
                        if (active < 0) active = 0;
                    }
                }
                const decorations = rebuild ? DecorationSet.create(tr.doc, hitDecorations(matches, active))
                    : updateHitDecorations(tr, previous, matches, active, edit?.textChanged ? edit : null);
                return { query, matches, active, markers, decorations };
            },
        },
        props: {
            decorations: state => searchKey.getState(state).decorations,
            nodeViews: { protected: protectedView },

        },
    });
}

export function updateFindControls() {
    const { query, matches, active } = searchKey.getState(view.state);
    controls.findCount.textContent = matches.length
        ? (active + 1) + ' of ' + matches.length : query ? 'No matches' : '';
    controls.findPrev.disabled = controls.findNext.disabled = !matches.length;
    controls.replaceOne.disabled = !editing.canEdit || active < 0 || matches[active].readOnly;
    controls.replaceAll.disabled = !editing.canEdit || !matches.some(match => !match.readOnly);
}

export function dispatchSearch(action, scroll = true) {
    view.dispatch(view.state.tr.setMeta(searchKey, action));
    if (scroll) view.dom.querySelector('.find-active')?.scrollIntoView({ block: 'nearest' });
}

export function openFind(replace = false) {
    const { selection, doc } = view.state;
    if (controls.findPanel.hidden) {
        const text = selection.$from.sameParent(selection.$to) ? doc.textBetween(selection.from, selection.to) : '';
        if (text && !text.includes('\n')) controls.findText.value = text;
        controls.findPanel.hidden = false;
        controls.findToggle.setAttribute('aria-expanded', 'true');
        dispatchSearch({ query: controls.findText.value, from: selection.from });
    }
    const input = replace && controls.findText.value ? controls.replaceText : controls.findText;
    input.focus();
    input.select();
}

export function closeFind() {
    controls.findPanel.hidden = true;
    controls.findToggle.setAttribute('aria-expanded', 'false');
    dispatchSearch({ query: '' }, false);
    view.focus();
}

export function replaceMatches(all) {
    if (!editing.canEdit) return;
    const { matches, active } = searchKey.getState(view.state);
    const targets = all ? matches.filter(match => !match.readOnly) : [matches[active]];
    if (!targets.length || !targets[0] || targets[0].readOnly) return;
    const value = controls.replaceText.value;
    const tr = view.state.tr;
    for (const { from, to } of targets.slice().reverse()) {
        if (tr.doc.textBetween(from, to) === value) continue;
        const marks = tr.doc.resolve(from).nodeAfter?.marks ?? [];
        tr.replaceWith(from, to, value ? schema.text(value, marks) : Fragment.empty);
    }
    if (!tr.docChanged) {
        if (!all) dispatchSearch({ direction: 1 });
        return;
    }
    const from = all ? tr.selection.from : tr.mapping.map(targets[0].to, 1);
    tr.setMeta(searchKey, { from });
    view.dispatch(closeHistory(tr));
    view.dispatch(closeHistory(view.state.tr));
    view.dom.querySelector('.find-active')?.scrollIntoView({ block: 'nearest' });
}

export function bindSearch() {
    controls.findToggle.addEventListener('click', () => {
        if (controls.findPanel.hidden) openFind();
        else closeFind();
    });
    controls.findText.addEventListener('input', () => {
        dispatchSearch({ query: controls.findText.value, from: view.state.selection.from });
    });
    controls.findPrev.addEventListener('click', () => dispatchSearch({ direction: -1 }));
    controls.findNext.addEventListener('click', () => dispatchSearch({ direction: 1 }));
    controls.replaceOne.addEventListener('click', () => replaceMatches(false));
    controls.replaceAll.addEventListener('click', () => replaceMatches(true));
    controls.findClose.addEventListener('click', closeFind);
}
