import { drafts } from '../access.js';
import { byId, objects, pageDistances, pageFields, pageInputs, pageOptions, pageSetup, pageStories } from '../controls.js';
import { model } from '../document/sources.js';
import { showNotice } from '../save/notice.js';
import { objectValues } from './values.js';

export const pageOptionLabels = {
    columns: 'Columns', columnGap: 'Column spacing',
    headerText: 'Header', footerText: 'Footer', headerDistance: 'Header from top', footerDistance: 'Footer from bottom',
    differentFirstPage: 'Different first page', footerPageNumbering: 'Footer page numbers',
};
const paperSizes = { letter: [612, 792], a4: [595.3, 841.9] };
const marginPresets = {
    normal: { top: 72, right: 72, bottom: 72, left: 72 },
    narrow: { top: 36, right: 36, bottom: 36, left: 36 },
    wide: { top: 72, right: 144, bottom: 72, left: 144 },
};

export function pageSetupAvailable() {
    return model.revision.canEditPageSetup === true && model.revision.canWrite !== false &&
        pageFields.every(field => Number.isFinite(model.revision.layout?.page?.[field]));
}

export function updatePageFields(target) {
    const { size, orientation, margins } = pageSetup;
    const landscape = orientation.value === 'landscape';
    const { width, height } = pageInputs;
    if (target === size && paperSizes[size.value]) {
        const [short, long] = paperSizes[size.value];
        width.value = landscape ? long : short;
        height.value = landscape ? short : long;
    } else if (target === orientation && landscape !== (width.valueAsNumber > height.valueAsNumber)) {
        [width.value, height.value] = [height.value, width.value];
    } else if (target === margins && marginPresets[margins.value]) {
        for (const [field, value] of Object.entries(marginPresets[margins.value])) pageInputs[field].value = value;
    }

    const gap = pageOptions.columnGap;
    gap.readOnly = pageOptions.columns.value === '1';
    if (gap.readOnly && target === pageOptions.columns) gap.value = drafts.object.initial.columnGap;
    gap.title = gap.readOnly ? 'Choose two or three columns to adjust spacing.' : '';
    const page = objectValues('pageSetup');
    const rotated = page.width > page.height;
    orientation.value = rotated ? 'landscape' : 'portrait';
    orientation.disabled = !width.validity.valid || !height.validity.valid || page.width === page.height;
    size.value = Object.keys(paperSizes).find(key => {
        const [short, long] = paperSizes[key];
        return page.width === (rotated ? long : short) && page.height === (rotated ? short : long);
    }) ?? 'custom';
    margins.value = Object.keys(marginPresets).find(key =>
        Object.entries(marginPresets[key]).every(([field, value]) => page[field] === value)) ?? 'custom';
    for (const field of ['top', 'bottom', 'left', 'right', ...Object.keys(pageDistances)]) {
        const axis = field === 'left' || field === 'right' ? page.width : page.height;
        (pageInputs[field] ?? pageDistances[field]).max = Number.isFinite(axis) ? String(axis * .4) : '';
    }
    const help = byId('word-page-first-help');
    help.hidden = !page.differentFirstPage;
    const { firstHeader, firstFooter } = model.revision.layout.page;
    help.textContent = firstHeader?.length || firstFooter?.length
        ? 'These fields edit the default header and footer. Shared content also changes on page 1.'
        : 'Page 1 has no header or footer. Text and page numbers below start on page 2.';
}

function validateStoryText(input, value) {
    if (value.length <= input.maxLength && !/[\p{Cc}\p{Cs}\u2028\u2029\ufffe\uffff]/u.test(value)) return true;
    objects.error.textContent = 'Use a single line of up to 512 characters.';
    if (drafts.object.story) showNotice(objects.error.textContent);
    input.focus();
    return false;
}

export function validatePageSetup(page) {
    const story = drafts.object.story;
    if (story) return validateStoryText(story.input, page[story.field]);
    for (const [field, input] of Object.entries({ ...pageInputs, ...pageDistances })) {
        if (input.disabled || field in pageDistances && page[field] === drafts.object.initial[field]) continue;
        const dimension = field === 'width' || field === 'height';
        const axis = field === 'left' || field === 'right' ? page.width : page.height;
        // Check the limit again at Word's twentieth-of-a-point precision.
        if (input.validity.valid && (dimension || Math.round(page[field] * 20) <= Math.round(axis * 20) * .4)) continue;
        objects.error.textContent = dimension ? 'Enter a width and height from 144 to 1584 pt.'
            : field in pageDistances ? 'Enter a distance between 0 and 40% of the page height.'
            : 'Each margin must be between 0 and 40% of the corresponding page dimension.';
        input.focus();
        return false;
    }
    for (const [field, input] of Object.entries(pageStories)) {
        if (page[field] !== undefined && !validateStoryText(input, page[field])) return false;
    }
    if (page.columns > 1) {
        const twips = pt => Math.round(pt * 20);
        const usable = twips(page.width) - twips(page.left) - twips(page.right);
        const required = twips(36) * page.columns + twips(page.columnGap) * (page.columns - 1);
        if (!pageOptions.columnGap.validity.valid || !(required <= usable)) {
            objects.error.textContent = !pageOptions.columnGap.validity.valid
                ? 'Enter column spacing from 0 to 144 pt.'
                : 'Leave at least 36 pt per column. Reduce the spacing or margins, or choose fewer columns.';
            pageOptions.columnGap.focus();
            return false;
        }
    }
    return true;
}

export function pageStoryTarget(page, kind, first) {
    const prefix = kind === 'header' ? 'firstHeader' : 'firstFooter';
    const separate = page.differentFirstPage && page[prefix + 'Shared'] !== true;
    const field = (separate && first ? prefix : kind) + 'Text';
    if (typeof page[field] !== 'string') return null;
    return { field, scope: !separate ? 'All pages' : first ? 'First page' : 'From page 2' };
}

export function placePageStoryInput(story, region) {
    // Number fields are separate spans managed by pagination. Replace only the label.
    story.label = region.querySelector('p > span:first-child');
    if (story.label) story.label.replaceWith(story.input);
    else region.append(story.input);
}
