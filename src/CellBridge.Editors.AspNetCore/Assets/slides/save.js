import { mountDiscussions } from '../discussions.js';
import { chartEdits } from './chart-data.js';
import { byId, notesField } from './dom.js';
import { cellDraftDirty } from './drafts.js';
import { busy, canSavePictureDraft } from './guards.js';
import {
    bindTextHistory, chartAction, chartMatches, future, history, historyUnavailable, historyView, record,
    recordAuthoring, retainHistory, trimRestoreHistory,
} from './history.js';
import { sameGroupPath } from './identity.js';
import { createSlidePresence } from './presence.js';
import { postRevision, postSlideEdit, request } from './requests.js';
import { session } from './session.js';
import { canCopyObject } from './shapes.js';
import { dirty, drafts, interaction, model, notesDrafts, saveState, textDirty } from './state.js';
import { objectMessage, setStatus, showError } from './status.js';

export function createSaveController({
    cellEditor, pictures, revisions, selectSlide, speakerNotes, textChanges, thumbnailRail, updateControls,
}) {
    const textEncoder = new TextEncoder();

    async function load() {
        byId('notice').hidden = true;
        setStatus('loading', 'Loading…');
        try {
            revisions.install(await request());
            const presence = createSlidePresence(selectSlide);
            mountDiscussions({
                snapshot: () => model,
                readSelection() {
                    if (dirty() || busy()) return null;
                    const target = presence.read();
                    if (!target) return null;
                    const { slide, shape } = target;
                    const object = model.deck.slides[slide].shapes[shape];
                    return object?.id > 0
                        ? { location: { slide, shape }, label: `Slide ${slide + 1}, object ${shape + 1}` }
                        : { location: { slide }, label: `Slide ${slide + 1}` };
                },
                jumpTo: anchor => presence.jump({ slide: anchor.slide, shape: anchor.shape ?? undefined }),
            });
            if (document.body.dataset.previewRevision) document.dispatchEvent(new Event('editor-version-ready'));
            if (model.presenceScope) session.collaborate({
                snapshot: () => ({
                    version: model.version, presenceScope: model.presenceScope, csrfToken: model.csrfToken,
                    canWrite: model.canWrite, canEdit: model.canEdit, draftScope: model.draftScope,
                }),
                draft: {
                    capture() {
                        if (!textDirty()) return null;
                        const changes = textChanges.pendingChanges().filter(change => !change.initial);
                        return changes.length ? changes : null;
                    },
                    describe: changes => changes.map(({ slide, shape, paragraph, text }) =>
                        `Slide ${slide + 1}, shape ${shape}, paragraph ${paragraph + 1}\n${text || '(empty)'}`).join('\n\n'),
                    replay: (changes, attempt) => postRevision(attempt,
                        JSON.stringify({ version: model.version, changes, history: model.historyToken })),
                },
                busy,
                presence,
                load: signal => request({ signal }),
                install: revisions.install,
                onPeerChange: pending => {
                    if (model.peerRefreshPending === pending) return;
                    model.peerRefreshPending = pending;
                    updateControls();
                },
            });
        } catch (error) {
            model.deck = null;
            model.canEdit = false;
            thumbnailRail.clearThumbnails();
            speakerNotes.updateNotesPane();
            setStatus('error', 'Open failed');
            showError(error.message, true);
        }
    }

    function postChanges(attempt, changes) {
        const body = JSON.stringify({ version: model.version, changes, history: model.historyToken });
        if (changes.length > 1000 || textEncoder.encode(body).length > 2 * 1024 * 1024) {
            throw new Error('A save can include up to 1,000 changes and 2 MiB. Undo some edits and try again.');
        }
        // The first edit to a character property can replace run values that the editor never received.
        saveState.savingMixedFormatBarrier = history.findLast(action => action.force && !action.wasForced &&
            action.paragraph.forceFormat.has(action.key));
        updateControls();
        return postRevision(attempt, body);
    }

    async function saveAuthoring(attempt) {
        const job = saveState.authoring;
        const replay = job.replay;
        // A structural command is valid only for the version and native IDs it was prepared against.
        // Never rebase or automatically resend it after a conflict.
        byId('notice').hidden = true;
        try {
            if (job.copyVersion != null && job.copyVersion !== model.version) {
                job.staleCopy = true;
                objectMessage('The presentation changed. Copy the object again.', true);
                return false;
            }
            if (job.interveningRevision || model.peerRefreshPending) {
                showError('The presentation changed. Review the current slide, then try the command again.', false);
                return false;
            }
            const stack = replay?.redo ? future : history;
            const edit = replay ? historyView(replay.action, replay.redo, model.deck.slides) : job.edit;
            if (replay && (!model.historyToken || stack.at(-1) !== replay.action || !edit)) {
                showError('The slide or object changed. This action cannot be undone or redone.', false);
                return false;
            }
            const previousSlides = model.deck.slides;
            const previousVersion = model.version;
            const chart = chartEdits.includes(edit.kind) && chartAction(edit, previousSlides);
            const mismatch = message => Object.assign(new Error(message), { status: 409 });
            if (chart && (previousSlides[edit.slide]?.slideId !== chart.slideId ||
                !chartMatches(previousSlides, chart, chart.before))) {
                throw mismatch('The chart data changed before it could be saved.');
            }
            if (edit.kind === 'renameSection' && (previousSlides[edit.slide]?.slideId !== edit.slideId ||
                previousSlides[edit.slide].canRenameSection !== true || model.deck.slideManagementReadOnly)) {
                throw mismatch('The section changed before it could be saved.');
            }
            const data = await postSlideEdit(attempt, edit, replay?.action.restore);
            if (replay && (data.version === previousVersion || !historyView(replay.action, !replay.redo, data.deck.slides))) {
                throw Object.assign(new Error('The saved result did not match the requested Undo or Redo.'), { status: 409 });
            }
            if (chart && (data.version === previousVersion || !chartMatches(data.deck.slides, chart, chart.after))) {
                throw mismatch('The saved chart data did not match the requested edit.');
            }
            if (edit.kind === 'renameSection' && (data.version === previousVersion ||
                data.deck.slides.length !== previousSlides.length ||
                data.deck.slides.some((slide, i) => slide.slideId !== previousSlides[i].slideId) ||
                data.deck.slides[edit.slide]?.sectionName !== edit.text)) {
                throw mismatch('The saved section did not match the requested name.');
            }
            if (edit.kind === 'tableText') {
                const slide = data.deck.slides[edit.slide];
                const original = previousSlides[edit.slide];
                const table = original.shapes.find(shape => shape.id === edit.shape);
                const matches = slide?.shapes.filter(shape => shape.id === edit.shape);
                const cell = matches?.[0]?.table?.rows[edit.row]?.cells.find(cell => cell.column === edit.column);
                if (data.version === previousVersion || slide?.slideId !== original.slideId || matches?.length !== 1 ||
                    !sameGroupPath(table, matches[0]) || cell?.text !== edit.text) {
                    throw mismatch('The saved table cell did not match the requested edit.');
                }
            }
            let copiedShape;
            if (edit.kind === 'copyObject') {
                const destination = edit.target ?? edit.slide;
                const before = previousSlides[destination];
                const after = data.deck.slides[destination];
                const previousIds = new Set(before.shapes.map(shape => shape.id));
                const added = after?.shapes.filter(shape => shape.id > 0 && !previousIds.has(shape.id));
                if (data.version === previousVersion || before.slideId !== after?.slideId || added?.length !== 1 ||
                    !canCopyObject(added[0]) || after.shapes.filter(shape => shape.id === added[0].id).length !== 1) {
                    throw Object.assign(new Error('The saved result did not identify one new object on the destination slide.'), { status: 409 });
                }
                [copiedShape] = added;
            }
            const previousIndex = model.index;
            revisions.install(data, edit, copiedShape);
            if (replay) {
                if (stack.at(-1) === replay.action) stack.pop();
                bindTextHistory(stack);
                if (model.historyToken) {
                    const destination = replay.redo ? history : future;
                    destination.push({ ...replay.action, restore: model.historyToken });
                } else historyUnavailable();
            } else if (data.version !== previousVersion) {
                job.historyAction = recordAuthoring(edit, previousSlides, model.deck.slides, previousIndex);
            } else retainHistory();
            job.completed = true;
            return true;
        } catch (error) {
            if (session.isSaveUnavailable(error)) return false;
            if (replay && [410, 422].includes(error.status)) trimRestoreHistory();
            const conflict = [401, 403, 404, 409].includes(error.status);
            saveState.failure = { conflict };
            showError(session.recoveryMessage || error.message + (conflict ? ' Copy your edits before reloading.' : ''), false);
            return false;
        } finally {
            job.edit = undefined;
        }
    }

    async function saveNotes(automatic, attempt) {
        if (notesField.compositionSlide != null || interaction.composingField) return false;
        const [slideId, { text, before }] = notesDrafts.entries().next().value;
        const slide = model.deck.slides.findIndex(slide => slide.slideId === slideId);
        const mismatch = message => Object.assign(new Error(message), { status: 409 });
        // Canvas edits made during the request belong above the saved notes in Undo.
        const previous = history.at(-1);
        interaction.typing = null;
        saveState.savingNotes = slideId;
        saveState.failure = null;
        byId('notice').hidden = true;
        updateControls();
        try {
            const notes = model.deck.slides[slide]?.notes;
            if (!notes || notes.readOnly || notes.text !== before)
                throw mismatch('The slide or its speaker notes changed before they could be saved.');
            const order = model.deck.slides.map(slide => slide.slideId);
            const data = await postSlideEdit(attempt, { kind: 'slideNotes', slide, slideId, text });
            if (data.version === model.version || data.mergeScope !== model.mergeScope || data.deck.slides.length !== order.length ||
                data.deck.slides.some((slide, i) => slide.slideId !== order[i]) ||
                data.deck.slides[slide].notes?.text !== text) {
                throw mismatch('The saved speaker notes did not match the requested edit.');
            }
            const draft = notesDrafts.get(slideId);
            if (draft.text === text) notesDrafts.delete(slideId);
            else draft.before = text;
            revisions.useRevision(data);
            const position = history.lastIndexOf(previous) + 1;
            if (model.historyToken) record({ edit: 'slideNotes', slideId, restore: model.historyToken }, position);
            else historyUnavailable(position);
            if (!model.canEdit) selectSlide(model.index);
            saveState.autosaved = automatic;
            if (!saveState.recoveryAuthoring) session.setRecoveryNeeded(!model.canEdit && notesDrafts.size !== 0);
            if (dirty()) session.changed();
            return true;
        } catch (error) {
            if (session.isSaveUnavailable(error)) return false;
            const conflict = [401, 403, 404, 409, 410].includes(error.status);
            saveState.failure = { conflict };
            const recovery = session.recoveryMessage;
            if (!conflict && !recovery && notesDrafts.get(slideId).text === before) notesDrafts.delete(slideId);
            if (dirty()) session.setRecoveryNeeded(true, drafts.authoring?.dialog);
            showError(recovery || error.message + (conflict ? ' Copy your edits before reloading.' : ''), !conflict && !recovery);
            return false;
        } finally {
            saveState.savingNotes = undefined;
            updateControls();
        }
    }

    async function save(automatic, attempt) {
        if (!model.canEdit || saveState.failure?.conflict) return false;
        if (!textDirty()) {
            if (notesDrafts.size) return saveNotes(automatic, attempt);
            return saveState.authoring?.edit ? saveAuthoring(attempt) : true;
        }
        let changes = textChanges.pendingChanges();
        saveState.savingShapeText = changes[0]?.initial;
        const previous = history.at(-1);
        saveState.recoverySlides = undefined;
        saveState.savingText = true;
        interaction.typing = saveState.failure = null;
        byId('notice').hidden = true;
        updateControls();
        try {
            let data;
            try {
                if (saveState.savingShapeText) {
                    const { slide, shape, text } = changes[0];
                    data = await postSlideEdit(attempt, { kind: 'shapeText', slide, shape, text });
                } else data = await postChanges(attempt, changes);
            } catch (error) {
                if (error.status !== 409 || notesDrafts.size || saveState.savingShapeText) throw error;
                attempt.checkSavePermission();
                if (typeof model.mergeScope !== 'string' || !model.mergeScope) throw error;
                const fresh = await request().catch(() => null);
                attempt.checkSavePermission();
                if (!fresh || fresh.mergeScope !== model.mergeScope || !fresh.canEdit || fresh.deck.readOnly ||
                    notesDrafts.size) throw error;
                if (!textChanges.mergeRemote(fresh.deck, changes)) {
                    if (fresh.deck.slides.length === model.deck.slides.length && fresh.deck.width === model.deck.width && fresh.deck.height === model.deck.height) {
                        saveState.recoverySlides = fresh.deck.slides;
                    }
                    throw error;
                }
                if (saveState.authoring) saveState.authoring.interveningRevision = true;
                revisions.useRevision(fresh);
                changes = textChanges.pendingChanges();
                updateControls();
                if (changes.length) data = await postChanges(attempt, changes);
            }
            if (data) {
                const barrier = history.lastIndexOf(saveState.savingMixedFormatBarrier);
                if (barrier >= 0) history.splice(0, barrier + 1);
                textChanges.rebase(data.deck, changes);
                revisions.useRevision(data);
                if (saveState.savingShapeText) {
                    // Collapse the initial typing into a single native creation.
                    // Keep formatting and edits typed during the request above it.
                    let position = history.lastIndexOf(previous) + 1;
                    for (let i = position - 1; i >= 0; i--) {
                        const action = history[i];
                        if (action.paragraph !== saveState.savingShapeText) continue;
                        if (action.key) position = i;
                        else {
                            history.splice(i, 1);
                            position--;
                        }
                    }
                    if (model.historyToken) record({ edit: 'shapeText', restore: model.historyToken }, position);
                    else historyUnavailable(position);
                }
            }
            if (!model.canEdit) selectSlide(model.index);
            saveState.autosaved = automatic;
            if (!saveState.recoveryAuthoring) session.setRecoveryNeeded(!model.canEdit && notesDrafts.size !== 0);
            if (dirty()) session.changed();
            return true;
        } catch (error) {
            if (session.isSaveUnavailable(error)) return false;
            if (session.recoveryMessage) saveState.uncertainChanges = changes;
            session.setRecoveryNeeded(true, drafts.authoring?.dialog);
            const conflict = error.status === 409;
            saveState.failure = { conflict };
            const message = session.recoveryMessage || error.message + (conflict ? ' Copy your edits before reloading.' : '');
            showError(message, !conflict && !session.recoveryMessage);
            return false;
        } finally {
            saveState.savingText = false;
            saveState.savingShapeText = undefined;
            saveState.savingMixedFormatBarrier = undefined;
            updateControls();
        }
    }

    byId('save').addEventListener('click', () => {
        if (cellDraftDirty()) void cellEditor.commitCellEditor(drafts.cell, true);
        else if (canSavePictureDraft()) void pictures.applyPictureEdit();
        else void session.flush({ explicit: true });
    });
    byId('retry').addEventListener('click', () => model.deck ? session.flush() : load());

    return { load, save };
}
