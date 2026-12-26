import { drafts, editing, objectEditsAvailable, writeBlocked } from '../access.js';
import {
    authoring, controls, objects, pageFields, pageInputs, pageOptions, pageSetup, pageStories, paragraphDialog,
} from '../controls.js';
import { model } from '../document/sources.js';
import { updateReviewControls } from '../review/controls.js';
import { showNotice } from '../save/notice.js';
import { sync, view } from '../session.js';
import { openObjectPanel, updateObjectControls } from './controls.js';
import { closeObjectEdit, submitObjectEdit } from './editor.js';
import {
    pageOptionLabels, pageSetupAvailable, pageStoryTarget, placePageStoryInput, updatePageFields,
} from './page-fields.js';
import { objectChanged, objectValues } from './values.js';

export function openPageSetup(anchor = pageSetup.button, focusField) {
    if (!editing.canEdit || writeBlocked() || drafts.object || paragraphDialog.open || view.composing || !pageSetupAvailable()) return;
    const page = model.revision.layout.page;
    for (const field of pageFields) pageInputs[field].value = page[field];
    for (const [field, input] of Object.entries(pageOptions)) {
        input.disabled = input.parentElement.hidden = page[field] == null;
        if (input.type === 'checkbox') input.checked = page[field] === true;
        else input.value = page[field] ?? '';
    }
    const storiesOnly = Boolean(focusField?.closest('.page-story, .page-distance'));
    pageSetup.fields.toggleAttribute('data-stories-only', storiesOnly);
    updatePageFields();
    drafts.object = { kind: 'pageSetup', trigger: anchor, initial: objectValues('pageSetup') };
    objects.pictureFields.hidden = authoring.tableFields.hidden = authoring.palette.hidden = authoring.uploadFields.hidden = true;
    objects.title.textContent = storiesOnly ? 'Header and footer' : 'Page setup';
    objects.error.textContent = objects.status.textContent = '';
    pageSetup.fields.hidden = false;
    pageSetup.button.setAttribute('aria-expanded', 'true');
    updateReviewControls();
    updateObjectControls();
    openObjectPanel(anchor);
    (focusField ?? pageSetup.size).focus();
}

export function bindPageSetup() {
    pageSetup.button.addEventListener('click', () => openPageSetup());
    for (const command of pageSetup.commands) {
        const key = command.dataset.pageField;
        command.addEventListener('click', () => {
            if (command.disabled || key in pageOptions && model.revision.layout?.page?.[key] == null) return;
            openPageSetup(command, pageOptions[key] ?? pageSetup[key]);
        });
    }
    controls.editor.addEventListener('word-pagination', () => {
        const story = drafts.object?.story;
        if (!story || story.input.isConnected) return;
        const regions = controls.editor.querySelectorAll('.word-page-frame > .word-' + story.kind);
        const index = Math.min(story.index, regions.length - 1);
        const target = pageSetupAvailable() && pageStoryTarget(model.revision.layout.page, story.kind, index === 0);
        if (regions[index] && target?.field === story.field) placePageStoryInput(story, regions[index]);
        else {
            // A reflow can remove every page using this story. Keep its draft off the unrelated first page.
            story.label = null;
            pageSetup.storyStatus.append(story.input);
        }
        if (!drafts.object.saving && document.activeElement === document.body) story.input.focus({ preventScroll: true });
    });
    controls.editor.addEventListener('dblclick', event => {
        const region = event.target.closest('.word-page-frame > :is(.word-header, .word-footer)');
        if (!region || pageSetup.button.disabled || !editing.canEdit || !objectEditsAvailable() || !pageSetupAvailable() ||
            drafts.object || paragraphDialog.open || view.composing) return;
        const kind = region.classList.contains('word-header') ? 'header' : 'footer';
        const page = model.revision.layout.page;
        const frame = region.parentElement;
        const index = [...frame.parentElement.children].indexOf(frame);
        const target = pageStoryTarget(page, kind, index === 0);
        if (!target) return;
        event.preventDefault();
        const input = document.createElement('input');
        input.id = 'word-story-text';
        input.type = 'text';
        input.autocomplete = 'off';
        input.maxLength = pageStories[kind + 'Text'].maxLength;
        input.value = page[target.field];
        const name = pageOptionLabels[kind + 'Text'] + ' · ' + target.scope;
        input.setAttribute('aria-label', name);
        pageSetup.storyStatus.textContent = name + ' · Enter saves · Esc cancels';
        const story = { ...target, input, kind, index };
        const initial = Object.fromEntries([...pageFields, ...Object.keys(pageOptions), target.field]
            .filter(field => page[field] != null).map(field => [field, page[field]]));
        const pending = drafts.object = { kind: 'pageSetup', story, initial, trigger: view.dom };
        objects.error.textContent = '';
        placePageStoryInput(story, region);
        function finish(cancel = false) {
            if (drafts.object !== pending || pending.saving) return;
            if (cancel || !objectChanged()) closeObjectEdit(undefined, { focus: document.activeElement === input });
            else void submitObjectEdit();
        }
        input.addEventListener('input', () => {
            pending.saveFailed = false;
            if (!sync.failure && objects.error.textContent && controls.noticeText.textContent === objects.error.textContent) showNotice();
            updateObjectControls();
        });
        input.addEventListener('keydown', key => {
            if (key.isComposing || !(key.key === 'Escape' || key.key === 'Enter' ||
                (key.ctrlKey || key.metaKey) && key.key.toLowerCase() === 's')) return;
            key.preventDefault();
            finish(key.key === 'Escape');
        });
        input.addEventListener('blur', () => {
            if (input.isConnected && !pending.saveFailed) finish();
        });
        updateReviewControls();
        updateObjectControls();
        input.focus({ preventScroll: true });
        input.select();
    });
}
