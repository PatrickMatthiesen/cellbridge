(() => {
    'use strict';

    const byId = id => document.getElementById(id);
    const canvas = byId('canvas');
    const stage = canvas.parentElement;
    const rail = byId('thumbnails');
    const status = byId('save-status');
    const notesToggle = byId('notes-toggle');
    const notesPane = byId('notes-pane');
    let notesText = byId('notes-text');
    let notesFieldSlide;
    let notesFieldBaseline;
    const notesDrafts = new Map();
    const formatTools = byId('paragraph-tools');
    const textToolsButton = byId('text-tools-button');
    const textTools = byId('text-tools');
    const addTextButton = byId('add-shape-text');
    const spacingInput = byId('character-spacing');
    const boxControls = textTools.querySelectorAll('[data-box]');
    const fontInput = byId('font-family');
    const sizeInput = byId('font-size');
    const colorInput = byId('text-color');
    const findButton = byId('find');
    const findBar = byId('find-bar');
    const findText = byId('find-text');
    const findResult = byId('find-result');
    const findPrevious = byId('find-previous');
    const findNext = byId('find-next');
    const mixedHint = byId('format-mixed');
    const formatReason = byId('format-unavailable');
    const newSlideButton = byId('new-slide');
    const layoutButton = byId('new-slide-layout');
    const changeLayoutButton = byId('change-slide-layout');
    const drawButton = byId('draw-on-slide');
    const linkButton = byId('slide-link');
    const linkDialog = byId('slide-link-dialog');
    const linkUrl = byId('slide-link-url');
    const openLink = byId('slide-link-open');
    const slideActions = byId('slide-actions');
    const duplicateSlideButton = byId('duplicate-slide');
    const deleteSlideButton = byId('delete-slide');
    const presentButton = byId('present');
    const objectActions = byId('object-actions');
    const duplicateObjectButton = byId('duplicate-object');
    const objectSelectionCount = byId('object-selection-count');
    const objectCommandStatus = byId('object-command-status');
    const pictureTools = byId('picture-tools');
    const pictureAlt = byId('picture-alt-text');
    const picturePreview = byId('picture-preview');
    const pictureEdges = { left: 'right', right: 'left', top: 'bottom', bottom: 'top' };
    const noCrop = { left: 0, top: 0, right: 0, bottom: 0 };
    const paintTools = byId('slide-paint-tools');
    const paintButtons = document.querySelectorAll('[data-slide-paint]');
    const paintPalette = byId('slide-paint-palette');
    const paintReset = byId('slide-paint-reset');
    const fillModes = byId('slide-fill-modes');
    const gradientForm = byId('slide-gradient');
    const gradientAngle = byId('gradient-angle');
    const gradientScaled = byId('gradient-scaled');
    const gradientStop = byId('gradient-stop');
    const gradientColor = byId('gradient-color');
    const gradientPosition = byId('gradient-position');
    const gradientOpacity = byId('gradient-opacity');
    const gradientAdd = byId('gradient-add');
    const gradientRemove = byId('gradient-remove');
    const alignObjects = byId('align-objects');
    const tableToolsButton = byId('table-tools-button');
    const tableTools = byId('table-tools');
    const tableLayoutTools = tableTools.querySelectorAll('[data-table-layout]');
    const tableCommands = tableTools.querySelectorAll('[data-table-command]');
    const tableInputs = tableTools.querySelectorAll('input');
    const tableEditCell = byId('table-edit-cell');
    const separateTableButton = byId('separate-table-objects');
    const tableHeight = byId('table-height');
    const tableWidth = byId('table-width');

    const chartDialog = byId('chart-dialog');
    const chartTable = byId('chart-values');
    const chartField = document.createElement('input');
    chartField.id = 'chart-point-value';
    chartField.autocomplete = 'off';
    chartField.setAttribute('aria-describedby', 'chart-data-status chart-point-status');
    const seriesEditor = byId('chart-series-editor');
    const seriesFields = {
        color: byId('chart-series-color'), dashed: byId('chart-series-dashed'), markers: byId('chart-series-markers'),
    };
    const chartEdits = ['chartPoint', 'chartLabel', 'chartSeries'];
    const chartApply = byId('chart-point-apply');
    const chartCancel = byId('chart-point-cancel');
    const chartClose = byId('chart-close');
    const shapeDialog = byId('shape-dialog');
    const objectBoundsDialog = byId('object-bounds-dialog');
    const lineStyleButton = byId('line-style');
    const lineStyleDialog = byId('line-style-dialog');
    const lineFields = lineStyleDialog.querySelector('form').elements;
    const tableDialog = byId('table-dialog');
    mixedHint.title = 'Formatting applies to the whole paragraph. After a mixed property is changed and saved, Undo cannot restore its original values.';
    const marks = ['bold', 'italic', 'underline', 'strike'].map(byId);
    const lists = [...formatTools.querySelectorAll('[data-list]')];
    const alignments = [...formatTools.querySelectorAll('[data-align]'), ...textTools.querySelectorAll('[data-align]')];
    const characterFormatKeys = ['bold', 'italic', 'underline', 'strike', 'fontFamily', 'fontSize', 'characterSpacing', 'color'];
    const formatKeys = [...characterFormatKeys, 'align', 'list'];
    const distributedAlignments = ['dist', 'thaiDist'];
    const justifiedAlignments = ['just', 'justLow', ...distributedAlignments];
    const supportedAlignments = ['left', 'center', 'right', ...justifiedAlignments];
    const defaultColor = '#1D2736';
    const svgNamespace = 'http://www.w3.org/2000/svg';
    const textEncoder = new TextEncoder();
    const polygons = {
        triangle: [[.5, 0], [1, 1], [0, 1]],
        rtTriangle: [[0, 0], [1, 1], [0, 1]],
        diamond: [[.5, 0], [1, .5], [.5, 1], [0, .5]],
        chevron: [[0, 0], [.75, 0], [1, .5], [.75, 1], [0, 1], [.25, .5]],
        parallelogram: [[.25, 0], [1, 0], [.75, 1], [0, 1]],
        hexagon: [[.25, 0], [.75, 0], [1, .5], [.75, 1], [.25, 1], [0, .5]],
    };
    const dashes = {
        dot: [1, 3], dash: [4, 3], lgDash: [8, 3], dashDot: [4, 3, 1, 3],
        lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3],
        sysDash: [3, 1], sysDot: [1, 1], sysDashDot: [3, 1, 1, 1], sysDashDotDot: [3, 1, 1, 1, 1, 1],
    };
    let markerId = 0;
    const editableSize = value => value >= 1 && value <= 400;
    const history = [];
    const future = [];
    const changed = new Set();
    const thumbnails = new Map();
    const previews = new WeakMap();
    const fields = new Map();
    const thumbnailObserver = typeof IntersectionObserver === 'function'
        ? new IntersectionObserver(observeThumbnailVisibility, { root: rail }) : null;
    let pageAway = false;
    let deck;
    let version;
    // The latest save authorizes the chain. Only structural entries supply a restore target.
    let historyToken;
    let peerRefreshPending = false;
    let csrfToken;
    let revisionImages;
    let mergeScope;
    let presenceScope;
    let canWrite;
    let canEdit = false;
    let index = 0;
    let savingText = false;
    let savingShapeText;
    let savingNotes;
    let notesOpen = false;
    let notesCompositionSlide;
    let savingMixedFormatBarrier;
    let autosaved = false;
    let failure;
    let recoverySlides;
    let recoveryAuthoring;
    let chartView;
    let chartDraft;
    let sectionDraft;
    let authoringDraft;
    let tableSizeDraft;
    let tableDrag;
    let uncertainChanges;
    let presenting = false;
    let typing;
    let composingField;
    let activeParagraph;
    let displayedSize = '';
    const findLines = new Map();
    let findMatches = [];
    let findNumber = 0;
    let findHighlight;
    let focusBeforeFind;
    let authoring;
    let choosingImage = false;
    let pickedImage;
    let pictureDraft;
    let selectedObjects = [];
    let selectedShape;
    let copiedObject;
    let menuClipboardWrite;
    let paintEdit;
    let objectFrame;
    let gesture;
    let cancelDrawing;
    let cornerDrag;
    let thumbnailDrag;
    let thumbnailDrop;
    let pointerDownOnCanvas = false;
    let cellAnchor;
    let activeCell;
    let cellDraft;
    const objects = new Map();
    const colorHex = /^#[0-9a-f]{6}$/i;
    const tablePaintHex = /^#[0-9a-f]{6}(?:[0-9a-f]{2})?$/i;
    const insertion = ['insertShape', 'insertImage', 'tableInsert'];
    const boundsKeys = ['x', 'y', 'width', 'height'];
    const emuPerPoint = 12700;
    const lineTypes = [
        ['line', 'Line', ''],
        ['lineArrow', 'Line arrow', 'M26 20h8v-8'],
        ['lineDoubleArrow', 'Double arrow', 'M26 20h8v-8 M14 4H6v8'],
    ];
    const objectSelectionLimit = 64;
    const objectClipboardType = 'application/x-cellbridge-slide-object';
    const commandModifier = /Mac|iPhone|iPad/.test(navigator.platform) ? 'Meta+' : 'Control+';
    const copyUnavailable = 'Select one editable top-level text box, simple shape, line, picture, or table to copy.';
    const paintChoices = {
        shapeFill: ['Shape fill', 'No fill', shape => shape.drawing?.fill],
        shapeOutline: ['Shape outline', 'No outline', shape => shape.drawing?.stroke],
        background: ['Slide background', 'Reset background', (_, slide) => slide.background],
    };
    const slideLayouts = [
        ['title', 'Title slide', [
            ['title', 22, 24, 68, 6], ['text', 34, 36, 44, 3],
        ]],
        ['titleContent', 'Title and content', [
            ['title', 10, 9, 47, 5], ['content', 10, 20, 92, 33],
        ]],
        ['section', 'Section header', [
            ['title', 10, 34, 67, 6], ['text', 10, 46, 43, 3],
        ]],
        ['twoContent', 'Two content', [
            ['title', 10, 9, 47, 5], ['content', 10, 20, 43, 33], ['content', 59, 20, 43, 33],
        ]],
        ['comparison', 'Comparison', [
            ['title', 10, 9, 47, 5], ['text', 10, 21, 28, 4], ['text', 59, 21, 28, 4],
            ['content', 10, 29, 43, 24], ['content', 59, 29, 43, 24],
        ]],
        ['titleOnly', 'Title only', [['title', 10, 9, 47, 5]]],
        ['blank', 'Blank', []],
        ['contentCaption', 'Content with caption', [
            ['title', 10, 10, 32, 5], ['title', 10, 18, 24, 5], ['text', 10, 32, 30, 3],
            ['text', 10, 39, 23, 3], ['content', 48, 10, 54, 43],
        ]],
    ];
    const placeholderPrompts = {
        Title: 'Click to add title', Subtitle: 'Click to add subtitle', Content: 'Click to add content',
        Heading: 'Click to add heading', Caption: 'Click to add caption',
    };
    const textDirty = () => changed.size > 0;
    const dirty = () => textDirty() || notesDrafts.size !== 0 || Boolean(authoring?.edit);
    const session = window.CellBridgeSession({
        dirty, save, recovery: recoveryReport,
        downloadVersion: () => version,
    });
    document.addEventListener('editorsaveavailabilitychange', () => {
        if (deck) {
            updateSaveStatus();
            updatePictureTools();
        }
    });

    function setStatus(state, message) {
        status.dataset.state = state;
        if (status.textContent !== message) status.textContent = message;
    }

    function updateControls() {
        if (cellDraft) cellDraft.field.readOnly = cellDraft.saving || !mayAuthor();
        if (chartDraft) updateChartEditor();
        if (authoringDraft) updateAuthoringDialog();
        const last = history.at(-1);
        const committing = savingText && (last?.key === 'fontSize' && !editableSize(last.before) ||
            last === savingMixedFormatBarrier);
        const next = future.at(-1);
        const blocked = !mayAuthor() || savingNotes || notesDrafts.size || Boolean(savingShapeText || pictureDraft);
        const unavailable = action => !action || Boolean(action.restore && (savingText || peerRefreshPending || !historyToken ||
            deck.slideManagementReadOnly && ['slideMove', 'slideDuplicate', 'slideInsert', 'slideDelete', 'slideLayout', 'renameSection'].includes(action.edit)));
        byId('undo').disabled = blocked || Boolean(committing) || unavailable(last);
        byId('redo').disabled = blocked || unavailable(next);
        updateAuthoringControls();
        updateNotesPane();
        updateSaveStatus();
    }

    function updateSaveStatus() {
        byId('save').disabled = !canEdit || !(dirty() || cellDraftDirty() || canSavePictureDraft()) || savingText || !!savingNotes || !!authoring ||
            !!failure?.conflict || Boolean(session.recoveryMessage || session.saveBlock);
        if (savingText || savingNotes || authoring) setStatus('saving', 'Saving…');
        else if (session.recoveryMessage || failure?.conflict) setStatus('error', 'Reload required');
        else if (session.saveBlock && (canEdit || dirty())) setStatus('error', 'Save blocked');
        else if (failure) setStatus('error', 'Save failed');
        else if (!canEdit) setStatus('readonly', 'Read-only');
        else if (dirty()) setStatus('dirty', 'Unsaved changes');
        else if (session.draftDirty) setStatus('dirty', 'Draft');
        else setStatus('saved', autosaved ? 'Autosaved' : 'Saved');
    }

    function updateNotesPane() {
        const slide = deck?.slides[index];
        const draft = notesDrafts.get(slide?.slideId);
        const notes = slide?.notes;
        notesToggle.disabled = !slide;
        notesToggle.hidden = presenting;
        notesPane.hidden = !notesOpen || !slide || presenting;
        notesToggle.setAttribute('aria-expanded', String(!notesPane.hidden));
        if (notesPane.hidden) return;

        const conflict = failure?.conflict || session.recoveryMessage;
        const readOnly = !canEdit || notes?.readOnly;
        const value = draft?.text ?? notes?.text ?? '';
        const resetField = notesFieldSlide !== slide.slideId ||
            !draft && notesFieldBaseline !== notes?.text && notesText.value !== value;
        const restoreFocus = resetField && document.activeElement === notesText;
        if (resetField) {
            // Native textarea undo must stay with the slide and the text it was based on.
            const replacement = notesText.cloneNode(false);
            notesText.replaceWith(replacement);
            notesText = replacement;
        }
        notesFieldSlide = slide.slideId;
        notesFieldBaseline = notes?.text;
        notesText.hidden = !notes && !draft;
        notesText.readOnly = readOnly || !notes || Boolean(conflict || authoring);
        notesText.placeholder = notesText.readOnly ? '' : 'Add speaker notes';
        if (notesText.value !== value) notesText.value = value;
        if (restoreFocus) (notesText.hidden ? notesToggle : notesText).focus({ preventScroll: true });
        const heading = byId('notes-heading');
        const title = 'Speaker notes for slide ' + (index + 1);
        if (heading.textContent !== title) heading.textContent = title;
        const hint = byId('notes-status');
        const message = draft && (conflict || readOnly || !notes) ? 'Copy your unsaved notes before reopening.' :
            !notes || notes.readOnly ? 'Open this slide in PowerPoint to edit its speaker notes.' :
            readOnly ? 'Speaker notes are read-only.' : '';
        if (hint.textContent !== message) hint.textContent = message;
    }

    function toggleNotes() {
        notesOpen = !notesOpen;
        updateNotesPane();
        (notesOpen && !notesText.hidden ? notesText : notesToggle).focus({ preventScroll: true });
    }

    function trackNotes() {
        const slide = deck?.slides[index];
        if (notesPane.hidden || notesText.readOnly || !slide?.notes ||
            (notesCompositionSlide != null && notesCompositionSlide !== slide.slideId)) return;
        const before = slide.notes.text;
        const text = notesText.value;
        if (text === before && savingNotes !== slide.slideId) notesDrafts.delete(slide.slideId);
        else notesDrafts.set(slide.slideId, { before, text, number: index + 1 });
        notifyChange();
    }

    function notifyChange() {
        if (!dirty() && !failure?.conflict && !session.recoveryMessage) {
            failure = null;
            byId('notice').hidden = true;
        }
        updateControls();
        refreshFind();
        session.changed();
    }

    function setText(paragraph, text) {
        paragraph.text = text;
        trackChange(paragraph);
        const preview = previews.get(paragraph);
        if (preview) preview.textContent = text;
        const field = fields.get(paragraph);
        if (field) field.parentElement.dataset.text = text;
        else {
            const line = findLines.get(paragraph);
            if (line) line.textContent = text;
        }
    }

    function currentFindMatch() {
        return findMatches.find(match => findNumber > match.start && findNumber <= match.end);
    }

    function showFindMatch(reveal = false) {
        findHighlight?.removeAttribute('data-find-match');
        const match = currentFindMatch();
        findHighlight = match?.slide === index ? findLines.get(match.paragraph) : undefined;
        findHighlight?.setAttribute('data-find-match', '');
        if (reveal) findHighlight?.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });

        const count = findMatches.at(-1)?.end ?? 0;
        findPrevious.disabled = findNext.disabled = !count;
        const message = !findText.value || findBar.hidden ? '' : !count ? 'No matches'
            : match ? 'Match ' + findNumber + ' of ' + count + ', slide ' + (match.slide + 1)
                : count === 1 ? '1 match' : count + ' matches';
        if (findResult.textContent !== message) findResult.textContent = message;
    }

    function refreshFind(reset = false) {
        if (findBar.hidden) return;
        const previous = reset ? undefined : currentFindMatch();
        const occurrence = previous ? findNumber - previous.start : 0;
        findMatches = [];
        findNumber = 0;
        if (findText.value) {
            const pattern = new RegExp(findText.value.replace(/[.*+?^$()|[\]\\{}]/g, '\\$&'), 'giu');
            let count = 0;
            for (const [slide, { shapes }] of deck.slides.entries()) {
                for (const shape of shapes) {
                    const { paragraphs, drawing } = shape;
                    const content = drawing?.image != null && drawing.altText ? [...paragraphs, shape] : paragraphs;
                    for (const paragraph of content) {
                        const start = count;
                        while (pattern.test(paragraph === shape ? drawing.altText : paragraph.text)) count++;
                        if (count === start) continue;
                        findMatches.push({ slide, paragraph, start, end: count });
                        if (previous?.paragraph === paragraph) findNumber = Math.min(start + occurrence, count);
                    }
                }
            }
        }
        if (reset) moveFind(1);
        else showFindMatch();
    }

    function moveFind(direction) {
        if (authoring) return;
        const count = findMatches.at(-1)?.end ?? 0;
        if (count) {
            if (currentFindMatch()?.slide === index) {
                findNumber = (findNumber - 1 + direction + count) % count + 1;
            } else if (direction > 0) {
                const match = findMatches.find(match => match.slide >= index) ?? findMatches[0];
                findNumber = match.start + 1;
            } else {
                const match = findMatches.findLast(match => match.slide <= index) ?? findMatches.at(-1);
                findNumber = match.end;
            }
            const match = currentFindMatch();
            if (match.slide !== index) selectSlide(match.slide);
        }
        showFindMatch(true);
    }

    function openFind() {
        if (!deck || presenting || authoring) return;
        const opening = findBar.hidden;
        if (opening) {
            focusBeforeFind = document.activeElement;
            findBar.hidden = false;
            findButton.setAttribute('aria-expanded', 'true');
        }
        findText.focus();
        if (opening) refreshFind(true);
        findText.select();
    }

    function closeFind(restoreFocus = true) {
        if (findBar.hidden) return;
        const hadFocus = findBar.contains(document.activeElement);
        findBar.hidden = true;
        findButton.setAttribute('aria-expanded', 'false');
        findMatches = [];
        findNumber = 0;
        showFindMatch();
        if (restoreFocus && hadFocus) {
            const target = focusBeforeFind?.isConnected && focusBeforeFind !== document.body
                ? focusBeforeFind : canvas.hidden ? findButton : canvas;
            target.focus({ preventScroll: true });
        }
        focusBeforeFind = undefined;
    }

    function trackChange(paragraph) {
        if (paragraph.text !== paragraph.saved || !paragraph.initial && formatKeys.some(key => formatChanged(paragraph, key))) changed.add(paragraph);
        else changed.delete(paragraph);
    }

    function formatChanged(paragraph, key) {
        return paragraph.format[key] !== paragraph.savedFormat[key] || paragraph.forceFormat.has(key);
    }

    function isMixedProperty(paragraph, key) {
        return paragraph.mixedProperties?.includes(key) ?? false;
    }

    function effectiveFormat(shape, format) {
        return {
            bold: format?.bold ?? Boolean(shape.bold),
            italic: format?.italic ?? false,
            underline: format?.underline ?? false,
            strike: format?.strike ?? false,
            list: format?.list ?? 'none',
            fontFamily: format?.fontFamily ?? '',
            fontSize: format?.fontSize ?? shape.fontSize,
            characterSpacing: format?.characterSpacing ?? 0,
            color: (format?.color ?? shape.color ?? defaultColor).toUpperCase(),
            align: format?.align ?? 'left',
        };
    }

    function prepareParagraph(shape, paragraph) {
        paragraph.saved = paragraph.text;
        paragraph.savedFormat = effectiveFormat(shape, paragraph.format);
        paragraph.format = { ...paragraph.savedFormat };
        paragraph.forceFormat = new Set();
    }

    function prepareParagraphs(slide) {
        for (const shape of slide.shapes)
            for (const paragraph of shape.paragraphs) prepareParagraph(shape, paragraph);
        return slide;
    }

    function sizeDraft() {
        return document.activeElement === sizeInput && (sizeInput.validity.badInput || sizeInput.value !== displayedSize);
    }

    function textLayoutDraft() {
        const control = document.activeElement;
        return control?.type === 'number' && textTools.contains(control) &&
            (control.validity.badInput || control.value !== control.defaultValue);
    }

    function cellDraftDirty() {
        return Boolean(cellDraft && cellDraft.field.value !== cellDraft.initial);
    }

    function chartDraftDirty() {
        if (!chartDraft) return false;
        if (chartDraft.address.edit === 'chartSeries') return Object.keys(seriesChanges()).length > 0;
        const { expected, exact, percent } = chartDraft;
        const text = chartField.value;
        if (chartDraft.address.edit === 'chartLabel') return text !== expected;
        const parsed = parseChartPoint(text, percent);
        return text.trim().replace(chartDecimalSeparator, '.') !== exact &&
            !(parsed?.significantDigits <= 15 && parsed.value === expected);
    }

    function changedDialogFields(baseline) {
        return baseline.some(([field, value]) => field.validity.badInput || field.value !== value);
    }

    function updateDraftWarning() {
        const hadDraft = session.draftDirty;
        session.setDraftDirty(sizeDraft() || textLayoutDraft() || cellDraftDirty() || pictureDraftDirty() || chartDraftDirty() || paintDraftDirty() || Boolean(tableSizeDraft) ||
            Boolean(sectionDraft && sectionDraft.field.value !== sectionDraft.initial) ||
            Boolean(authoringDraft?.dialog.open && changedDialogFields(authoringDraft.initial)));
        if (deck && (cellDraft || hadDraft !== session.draftDirty)) updateSaveStatus();
    }

    function showSize() {
        const size = selectedTextFormat()?.fontSize;
        const editable = editableSize(size);
        sizeInput.value = editable ? size : '';
        if (size != null && !editable) sizeInput.title = `${size} pt is outside the editable range of 1 to 400 pt.`;
        else sizeInput.removeAttribute('title');
        displayedSize = sizeInput.value;
        updateDraftWarning();
    }

    function canArrange() {
        return Boolean(selectedShape && !selectedShape.chart && !selectedShape.groupPath && !selectedShape.table?.textOnly);
    }

    function canEditObjectBounds(shape) {
        return shape && !shape.table && (canTransform(shape, 'move') || canTransform(shape, 'e'));
    }

    function arrangeTooltip() {
        const shape = selectedShape;
        if (canArrange()) return 'Arrange objects';
        if (shape?.chart) return 'Chart data, size and position';
        if (canFlip(shape) || canEditGradient(shape)) return 'Object actions';
        if (canEditObjectBounds(shape)) return 'Size and position. Layer order and deletion are unavailable inside a group.';
        if (!shape) return 'Select one object to arrange.';
        if (shape.table?.canSeparateObjects) return 'Separate the objects in Table tools to change their layer order.';
        if (shape.table?.textOnly) return byId('table-text-only').textContent;
        if (shape.groupPath && shape.table?.canEdit) {
            return canTransform(shape, 'move')
                ? 'Use the move handle to position the grouped table. Edit cells in Table tools.'
                : 'Use Table tools to edit the grouped table.';
        }
        return shape.groupPath ? 'Arrange commands are unavailable for this grouped object.' :
            'Arrange commands are unavailable for this object.';
    }

    function selectedTextFormat() {
        return activeParagraph?.format ?? (activeCell && cellTextFormat(selectedShape, activeCell));
    }

    function textBoxValue(box, key) {
        if (key === 'anchor') return box.anchor ?? 't';
        if (key === 'wrap') return box.wrap !== false;
        return box[key + 'Inset'];
    }

    function updateTextTools() {
        const shape = selectedShape;
        const editable = mayAuthor();
        const box = shape?.canEditTextBox === true && shape.textBox;
        const paragraph = activeParagraph || activeCell && !cellFormatReason();
        addTextButton.hidden = !canAddShapeText(shape);
        addTextButton.disabled = !editable || addTextButton.hidden;
        textToolsButton.disabled = !editable || !box && !paragraph;
        byId('paragraph-layout').hidden = !activeParagraph && !activeCell;
        spacingInput.disabled = !editable || !paragraph;
        if (document.activeElement !== spacingInput) {
            const mixed = activeParagraph && isMixedProperty(activeParagraph, 'characterSpacing') &&
                !activeParagraph.forceFormat.has('characterSpacing');
            spacingInput.defaultValue = spacingInput.value = mixed ? '' : selectedTextFormat()?.characterSpacing ?? '';
            spacingInput.placeholder = mixed ? 'Mixed' : '–';
        }
        byId('text-box-layout').hidden = !box;
        for (const control of boxControls) {
            control.disabled = !editable || !box;
            if (!box || document.activeElement === control) continue;
            const value = textBoxValue(box, control.dataset.box);
            if (control.dataset.box === 'wrap') control.setAttribute('aria-pressed', value);
            else if (control.type === 'number') control.defaultValue = control.value = value ?? '';
            else control.value = value;
        }
    }

    function updateFormatControls(resetSize = false) {
        const cellReason = activeCell && cellFormatReason();
        const format = canEdit && !presenting && !authoring && !cellReason ? selectedTextFormat() : undefined;
        const reason = format ? '' : !canEdit ? 'Presentation is read-only.' :
            cellReason || 'Select an editable paragraph or table cell.';
        if (formatReason.textContent !== reason) {
            formatReason.textContent = reason;
            formatTools.title = reason;
        }
        sizeInput.disabled = colorInput.disabled = fontInput.disabled = !format;
        const family = format && activeParagraph && isMixedProperty(activeParagraph, 'fontFamily') &&
            !activeParagraph.forceFormat.has('fontFamily') ? 'mixed' : format?.fontFamily ?? '';
        const imported = fontInput.querySelector('[data-imported]');
        if (imported && imported.value !== family) imported.remove();
        if (family && !Array.from(fontInput.options).some(option => option.value === family)) {
            const option = new Option(family, family);
            option.dataset.imported = '';
            fontInput.append(option);
        }
        fontInput.value = family;
        fontInput.title = format ? 'Font family: ' + fontInput.selectedOptions[0].textContent : 'Font family';
        if (resetSize || !sizeDraft()) showSize();
        colorInput.value = format?.color.slice(0, 7) ?? defaultColor;
        colorInput.parentElement.style.setProperty('--text-color', colorInput.value);
        const hint = activeParagraph?.mixed ? 'Mixed formatting' : '';
        if (mixedHint.textContent !== hint) mixedHint.textContent = hint;
        for (const button of lists) {
            button.disabled = !format || !activeParagraph;
            button.setAttribute('aria-pressed', String(format?.list === button.dataset.list));
        }
        for (const button of [...marks, ...alignments]) {
            button.disabled = !format;
            const mixed = format && activeParagraph && isMixedProperty(activeParagraph, button.id) &&
                !activeParagraph.forceFormat.has(button.id);
            button.setAttribute('aria-pressed', mixed ? 'mixed' : button.dataset.align ? format?.align === button.dataset.align :
                Boolean(format?.[button.id]));
        }
        updateTextTools();
    }

    function selectParagraph(paragraph) {
        if (paragraph && selectedObjects.length > 1) return;
        if (paragraph === activeParagraph) return;
        if (paragraph && activeCell) selectObject(undefined);
        fields.get(activeParagraph)?.parentElement.removeAttribute('data-active');
        activeParagraph = paragraph;
        fields.get(paragraph)?.parentElement.setAttribute('data-active', '');
        updateFormatControls(true);
    }

    function updateParagraphStyle(paragraph) {
        const field = fields.get(paragraph);
        if (field) layoutText(field.parentElement, paragraph);
        const preview = previews.get(paragraph);
        if (preview) layoutText(preview, paragraph);
    }

    function setFormat(paragraph, key, value, force) {
        paragraph.format[key] = value;
        if (force && isMixedProperty(paragraph, key)) paragraph.forceFormat.add(key);
        else paragraph.forceFormat.delete(key);
        trackChange(paragraph);
        updateParagraphStyle(paragraph);
        if (paragraph === activeParagraph) updateFormatControls();
    }

    function applyFormat(key, after, restoreFocus = true) {
        const paragraph = activeParagraph;
        if (!canEdit || presenting || authoring) return;
        if (!paragraph) {
            if (!activeCell || key === 'list' || cellFormatReason()) return;
            if (!canOpenSlidePanel()) {
                updateFormatControls(true);
                return;
            }
            const { row, column } = activeCell;
            const address = row === cellAnchor.row && column === cellAnchor.column ? { row, column } : rangeForCells();
            if (restoreFocus) selectedCellElement()?.focus({ preventScroll: true });
            void runEdit(tableEdit('tableTextFormat', { ...address, tableFormat: { [key]: after } }));
            return;
        }
        const before = paragraph.format[key];
        const wasForced = paragraph.forceFormat.has(key);
        const force = isMixedProperty(paragraph, key);
        if (before !== after || force && !wasForced) {
            typing = null;
            record({ slide: index, paragraph, key, before, after, wasForced, force });
            setFormat(paragraph, key, after, force);
            notifyChange();
        }
        if (restoreFocus) fields.get(paragraph).focus({ preventScroll: true });
    }

    function record(action, position = history.length) {
        if (action.paragraph) {
            // The object can disappear until a package restore brings back this exact slide.
            const slide = deck.slides[action.slide];
            const shape = slide.shapes.find(shape => shape.paragraphs.includes(action.paragraph));
            action.slideId = slide.slideId;
            action.shape = { id: shape.id, role: shape.role, groupPath: shape.groupPath };
            action.paragraphIndex = shape.paragraphs.indexOf(action.paragraph);
        }
        future.length = 0;
        history.splice(position, 0, action);
        if (history.length > 200) history.shift();
    }

    function textSelection(field) {
        return [field.selectionStart, field.selectionEnd, field.selectionDirection];
    }

    function edit(event, paragraph, beforeSelection) {
        const field = event.target;
        if (authoring || selectedObjects.length > 1) {
            field.value = paragraph.text;
            return;
        }
        const text = field.value;
        if (text === paragraph.text) return;

        const previous = history.at(-1);
        if (!typing || previous?.paragraph !== paragraph || typing.type !== event.inputType ||
            event.timeStamp - typing.time > 800 || typing.end !== field.selectionStart - (event.data?.length ?? 0)) {
            record({ slide: index, paragraph, before: paragraph.text, after: text, beforeSelection });
        } else {
            previous.after = text;
        }
        history.at(-1).afterSelection = textSelection(field);
        typing = { type: event.inputType, time: event.timeStamp, end: field.selectionStart };
        setText(paragraph, text);
        notifyChange();
    }

    function moveHistory(redo) {
        if (byId(redo ? 'redo' : 'undo').disabled || !mayAuthor() || busy(false)) return;
        typing = null;
        const stack = redo ? future : history;
        const action = stack.at(-1);
        if (action.restore) {
            void runEdit({ kind: 'restore' }, { action, redo });
            return;
        }
        stack.pop();
        (redo ? history : future).push(action);
        if (index !== action.slide) selectSlide(action.slide);
        if (selectedObjects.length > 1) selectObject(undefined);
        const field = fields.get(action.paragraph);
        const value = redo ? action.after : action.before;
        if (action.key) {
            setFormat(action.paragraph, action.key, value, redo ? action.force : action.wasForced);
        } else {
            field.value = value;
            const selection = redo ? action.afterSelection : action.beforeSelection;
            if (selection) field.setSelectionRange(...selection);
            setText(action.paragraph, value);
        }
        field.focus({ preventScroll: true });
        notifyChange();
    }

    async function insertSlide({ type, slide = index } = {}) {
        if (newSlideButton.disabled) return;
        if (await runEdit({ kind: 'slideInsert', slide, type })) {
            (canvas.querySelector('textarea') ?? canvas).focus();
        }
    }

    function slideLayoutPreview(type, diagram) {
        const preview = svgElement('svg', {
            class: 'slide-layout-preview', viewBox: '0 0 112 63', 'aria-hidden': 'true', 'data-layout': type,
        });
        for (const [style, x, y, width, height] of diagram) {
            preview.append(svgElement('rect', { class: style, x, y, width, height, rx: 1 }));
        }
        return preview;
    }

    function applySlideLayout(type, change, slide) {
        if (slide !== deck.slides[index]) return;
        if (!change) void insertSlide({ type });
        else if (!changeLayoutButton.disabled) void runEdit({ kind: 'slideLayout', type });
    }

    function showSlideLayouts(anchor, event, change = false) {
        const menu = window.CellBridgeMenu;
        const trigger = change ? changeLayoutButton : layoutButton;
        if (!menu || trigger.disabled || event?.defaultPrevented) return;
        if (anchor === trigger && trigger.getAttribute('aria-expanded') === 'true') {
            event?.preventDefault();
            menu.close(true);
            return;
        }
        const slide = deck.slides[index];
        menu.close();
        if (anchor === trigger) trigger.setAttribute('aria-expanded', 'true');
        menu.open({
            anchor, positionAnchor: anchor === layoutButton ? layoutButton.parentElement : anchor,
            event, id: 'slide-layout-gallery', label: trigger.getAttribute('aria-label'), columns: 2,
            items: slideLayouts.map(([type, label, diagram]) => ({
                label, preview: slideLayoutPreview(type, diagram),
                title: change ? 'Apply this layout to the current slide.' : 'Insert a new slide with this layout.',
                run: () => {
                    if (anchor.isConnected) applySlideLayout(type, change, slide);
                },
            })),
            onClose: () => { if (anchor === trigger) trigger.setAttribute('aria-expanded', 'false'); },
        });
    }

    function bindToolbarMenu(button, id, items, columns = 1) {
        function toggle(event) {
            const menu = window.CellBridgeMenu;
            if (!menu || button.disabled || event.defaultPrevented) return;
            if (button.getAttribute('aria-expanded') === 'true') {
                event.preventDefault();
                menu.close(true);
                return;
            }
            menu.close();
            button.setAttribute('aria-expanded', 'true');
            menu.open({
                anchor: button, id, label: button.getAttribute('aria-label'), items: items(), event, columns,
                onClose: () => button.setAttribute('aria-expanded', 'false'),
            });
        }
        bindToolbarMenuTrigger(button, toggle);
    }

    function bindToolbarMenuTrigger(button, toggle) {
        button.addEventListener('click', toggle);
        button.addEventListener('keydown', event => {
            if (event.key === 'ArrowDown' && !event.defaultPrevented && !event.altKey && !event.ctrlKey &&
                !event.metaKey && !event.shiftKey && !event.isComposing && !event.repeat) toggle(event);
        });
    }

    function shapeMenuItems(draw = false) {
        const outlines = {
            ...(draw && { textBox: 'M6 9V4h7m14 0h7v5m0 6v5h-7m-14 0H6v-5m9-7h10m-5 0v8m-3 0h6' }),
            rect: 'M6 4h28v16H6z',
            roundRect: 'M11 4h18q5 0 5 5v6q0 5-5 5H11q-5 0-5-5V9q0-5 5-5z',
            ellipse: 'M6 12a14 8 0 1 1 28 0 14 8 0 1 1-28 0z',
            triangle: 'M20 3 35 21H5z',
            diamond: 'M20 3 35 12 20 21 5 12z',
            arrow: 'M6 8h15V3l13 9-13 9v-5H6z',
        };
        const color = byId('shape-fill').defaultValue.toUpperCase();
        const items = Object.entries(outlines).map(([type, d]) => {
            const preview = svgElement('svg', { class: 'slide-shape-preview', viewBox: '0 0 40 24', 'aria-hidden': 'true' });
            preview.append(svgElement('path', { d, ...(type === 'textBox' && { fill: 'none' }) }));
            const label = byId('shape-type').querySelector(`[value="${type}"]`).label;
            const command = { kind: 'insertShape', type, ...(type !== 'textBox' && { color }) };
            return {
                label, preview, title: draw ? 'Click to place or drag to size.' : 'Insert this shape.',
                run: () => draw ? startDrawing(command, label) : runEdit(command),
            };
        });
        for (const [type, label, ends] of lineTypes) {
            const preview = svgElement('svg', { class: 'slide-shape-preview', viewBox: '0 0 40 24', 'aria-hidden': 'true' });
            preview.append(svgElement('path', { d: 'M6 4 34 20' + ends, fill: 'none', stroke: 'currentColor' }));
            const command = { kind: 'insertShape', type };
            items.push({ label, preview, run: () => draw ? startDrawing(command, label) : runEdit(command) });
        }
        if (draw) return [items[0], null, ...items.slice(1)];
        return [...items, null, { label: 'Customize shape…', run: () => {
            if (!canOpenSlidePanel()) return;
            byId('shape-type').value = 'rect';
            openShapeDialog(byId('insert-shape'));
        } }];
    }

    async function insertTextBox(bounds) {
        if (await runEdit({ kind: 'insertShape', type: 'textBox', ...bounds })) {
            fields.get(selectedShape?.paragraphs[0])?.focus({ preventScroll: true });
        }
    }

    function editor(shape, paragraph, label, prompt) {
        const wrapper = document.createElement('div');
        wrapper.className = 'paragraph';
        wrapper.dataset.text = paragraph.text;
        const field = document.createElement('textarea');
        field.rows = 1;
        field.readOnly = Boolean(authoring);
        field.maxLength = 32767;
        field.value = paragraph.text;
        field.placeholder = prompt;
        field.setAttribute('aria-label', label);
        let beforeSelection;
        field.addEventListener('input', event => {
            edit(event, paragraph, beforeSelection);
            beforeSelection = undefined;
        });
        field.addEventListener('focus', () => selectParagraph(paragraph));
        field.addEventListener('click', event => {
            if (authoring || objects.has(shape) && objectSelectionModifier(event, shape)) return;
            selectObject(objects.has(shape) ? shape : undefined);
            selectParagraph(paragraph);
        });
        field.addEventListener('blur', () => { typing = null; });
        field.addEventListener('compositionstart', () => { composingField = field; });
        field.addEventListener('compositionend', () => { if (composingField === field) composingField = null; });
        field.addEventListener('beforeinput', event => {
            if (event.inputType === 'historyUndo' || event.inputType === 'historyRedo') {
                event.preventDefault();
                moveHistory(event.inputType === 'historyRedo');
            } else beforeSelection = textSelection(field);
        });
        fields.set(paragraph, field);
        wrapper.append(field);
        layoutText(wrapper, paragraph);
        return wrapper;
    }

    function layout(element, shape) {
        const percent = value => String(100 * value) + '%';
        const matrix = shape.groupMatrix;
        Object.assign(element.style, {
            left: percent(shape.x / deck.width), top: percent(shape.y / deck.height),
            width: percent(shape.width / deck.width), height: percent(shape.height / deck.height),
            transformOrigin: matrix ? '0 0' : '',
            transform: matrix ? `matrix(${matrix.a}, ${matrix.b}, ${matrix.c}, ${matrix.d}, 0, 0)` :
                shape.drawing ? `rotate(${shape.drawing.rotation}deg) scale(${shape.drawing.flipHorizontal ? -1 : 1}, ${shape.drawing.flipVertical ? -1 : 1})` : '',
        });
    }

    function slidePoints(value) {
        return String(100 * value / deck.width) + 'cqw';
    }

    function layoutText(element, { format, typeface }) {
        if (format.list && format.list !== 'none') element.dataset.list = format.list;
        else delete element.dataset.list;
        layoutCharacters(element, format, typeface);
        layoutAlignment(element, format.align);
    }

    function layoutCharacters(element, format, typeface) {
        const family = format.fontFamily || typeface;
        Object.assign(element.style, {
            fontSize: slidePoints(format.fontSize),
            letterSpacing: format.characterSpacing ? slidePoints(format.characterSpacing) : 'normal',
            fontFamily: family ? JSON.stringify(family) + ', Calibri, Carlito, "Segoe UI", sans-serif' : '',
            fontWeight: format.bold ? '700' : '400', fontStyle: format.italic ? 'italic' : 'normal',
            textDecoration: [format.underline && 'underline', format.strike && 'line-through'].filter(Boolean).join(' '),
            color: format.color,
        });
    }

    function layoutAlignment(element, align) {
        element.style.textAlign = justifiedAlignments.includes(align) ? 'justify' : align;
        element.style.textAlignLast = distributedAlignments.includes(align) ? 'justify' : '';
    }

    function svgElement(tag, attributes) {
        const element = document.createElementNS(svgNamespace, tag);
        for (const [name, value] of Object.entries(attributes)) element.setAttribute(name, value);
        return element;
    }

    function renderPicture(drawing) {
        const source = deck.images?.[drawing.image];
        if (typeof source !== 'string' || !/^data:image\/(png|jpeg|gif|webp|bmp);base64,/.test(source)) return;
        const frame = document.createElement('div');
        frame.className = 'shape-picture';
        const image = document.createElement('img');
        image.alt = drawing.altText ?? '';
        image.draggable = false;
        image.setAttribute('decoding', 'async');
        image.src = source;
        if (drawing.crop) layoutPicture(image, drawing.crop);
        frame.append(image);
        return frame;
    }

    function layoutPicture(image, { left, top, right, bottom }) {
        const width = 1 - left - right, height = 1 - top - bottom;
        Object.assign(image.style, {
            left: `${-left / width * 100}%`, top: `${-top / height * 100}%`,
            width: `${100 / width}%`, height: `${100 / height}%`,
        });
    }

    function lineMarker(svg, path, side, type, color) {
        const paths = { triangle: 'M 0 0 L 10 5 L 0 10 Z', stealth: 'M 0 0 L 10 5 L 0 10 L 3 5 Z',
            arrow: 'M 0 0 L 10 5 L 0 10', diamond: 'M 0 5 L 5 0 L 10 5 L 5 10 Z',
            oval: 'M 0 5 A 5 5 0 1 1 10 5 A 5 5 0 1 1 0 5' };
        if (!Object.hasOwn(paths, type)) return;
        const id = 'slide-line-marker-' + (++markerId);
        // The shaft is 2.5 marker units wide. End it where the arrowhead still covers both edges.
        const refX = type === 'triangle' || type === 'stealth' ? 7.5 : 8.75;
        const marker = svgElement('marker', { id, viewBox: '0 0 10 10', markerWidth: 4, markerHeight: 4,
            refX, refY: 5, orient: 'auto-start-reverse', overflow: 'visible' });
        const open = type === 'arrow';
        marker.append(svgElement('path', { d: paths[type], fill: open ? 'none' : color,
            stroke: open ? color : 'none', 'stroke-width': 2.5, 'stroke-linejoin': 'round' }));
        svg.append(marker);
        path.setAttribute('marker-' + side, 'url(#' + id + ')');
    }

    function gradientDirection({ angle, scaled }, width, height) {
        const radians = angle * Math.PI / 180;
        const x = Math.cos(radians) * (scaled ? width : 1);
        const y = Math.sin(radians) * (scaled ? height : 1);
        const length = Math.hypot(x, y);
        return [x / length, y / length];
    }

    function gradientFill(svg, gradient, width, height) {
        const [x, y] = gradientDirection(gradient, width, height);
        const radius = (Math.abs(x) * width + Math.abs(y) * height) / 2;
        const id = 'slide-gradient-' + (++markerId);
        const fill = svgElement('linearGradient', { id, gradientUnits: 'userSpaceOnUse',
            x1: width / 2 - x * radius, y1: height / 2 - y * radius,
            x2: width / 2 + x * radius, y2: height / 2 + y * radius });
        for (const { offset, color } of gradient.stops) {
            fill.append(svgElement('stop', { offset, 'stop-color': color }));
        }
        svg.append(fill);
        return `url(#${id})`;
    }

    function backgroundGradient(gradient) {
        if (!gradient) return '';
        const [x, y] = gradientDirection(gradient, deck.width, deck.height);
        const angle = 90 + Math.atan2(y, x) * 180 / Math.PI;
        const stops = gradient.stops.map(({ offset, color }) => `${color} ${offset * 100}%`);
        return `linear-gradient(${angle}deg in srgb, ${stops.join(', ')})`;
    }

    function renderDrawing(shape, interactive = false) {
        const drawing = shape.drawing;
        if (!drawing) return;
        if (drawing.image != null) return renderPicture(drawing);
        const lineHit = interactive && drawing.geometry === 'line';
        if (!drawing.fill && !drawing.gradient && !drawing.stroke && !lineHit) return;
        if (drawing.geometry === 'custom' && !drawing.paths?.length) return;
        const width = shape.width || 1, height = shape.height || 1;
        const svg = svgElement('svg', { class: 'shape-drawing', viewBox: `0 0 ${width} ${height}`, 'aria-hidden': 'true' });
        svg.style.width = slidePoints(width);
        svg.style.height = slidePoints(height);
        const fill = drawing.gradient ? gradientFill(svg, drawing.gradient, width, height) : drawing.fill ?? 'none';
        const dash = drawing.customDash ?? (Object.hasOwn(dashes, drawing.dash) ? dashes[drawing.dash] : null);
        const dashArray = dash?.map(length => length * drawing.strokeWidth).join(' ');
        const connector = drawing.geometry === 'line' || /^(bent|curved)Connector[2-5]$/.test(drawing.geometry);
        if (drawing.paths?.length && drawing.cornerRadius == null) {
            for (const path of drawing.paths) {
                paint(svgElement('path', { d: path.data }), path.fill, path.stroke);
            }
        } else {
            paint(presetGeometry(shape, width, height), true, true);
        }
        if (lineHit) {
            const hit = presetGeometry(shape, width, height);
            hit.classList.add('line-hit');
            svg.append(hit);
        }
        return svg;

        function paint(geometry, filled, stroked) {
            geometry.setAttribute('fill', filled ? fill : 'none');
            geometry.setAttribute('stroke', stroked ? drawing.stroke ?? 'none' : 'none');
            geometry.setAttribute('stroke-width', drawing.strokeWidth);
            if (dashArray) geometry.setAttribute('stroke-dasharray', dashArray);
            if (connector && stroked && drawing.stroke) {
                lineMarker(svg, geometry, 'start', drawing.head, drawing.stroke);
                lineMarker(svg, geometry, 'end', drawing.tail, drawing.stroke);
            }
            svg.append(geometry);
        }
    }

    function presetGeometry(shape, width, height) {
        const { geometry } = shape.drawing;
        if (geometry === 'line') {
            return svgElement('line', { x1: 0, y1: 0, x2: shape.width, y2: shape.height });
        }
        if (geometry === 'ellipse') {
            return svgElement('ellipse', { cx: width / 2, cy: height / 2, rx: width / 2, ry: height / 2 });
        }
        if (geometry === 'rightArrow') {
            const neck = width - Math.min(width, height) / 2, top = height / 4, bottom = 3 * top;
            const points = `0,${top} ${neck},${top} ${neck},0 ${width},${height / 2} ${neck},${height} ${neck},${bottom} 0,${bottom}`;
            return svgElement('polygon', { points });
        }
        if (Object.hasOwn(polygons, geometry)) {
            const points = polygons[geometry].map(([x, y]) => `${x * width},${y * height}`).join(' ');
            return svgElement('polygon', { points });
        }
        const radius = geometry === 'roundRect' ? Math.min(width, height) * (shape.drawing.cornerRadius ?? 16.667) / 100 : 0;
        return svgElement('rect', { width, height, rx: radius });
    }

    function cellTextFormat(shape, cell) {
        return effectiveFormat({ fontSize: shape.fontSize, bold: cell.bold, color: cell.textColor }, cell.format);
    }

    function renderCellText(shape, cell) {
        const text = document.createElement('div');
        // The toolbar shows the first run. Run colors and weights are relative to the table style.
        const base = { ...cellTextFormat(shape, cell), color: cell.textColor ?? '', bold: cell.bold };
        const runs = cell.textRuns ?? [];
        layoutCharacters(text, base);
        layoutAlignment(text, base.align);
        // An ancestor decoration cannot be cancelled by a child run.
        const decorateRuns = runs.length && (base.underline || base.strike);
        if (decorateRuns) text.style.textDecoration = '';
        let runIndex = 0;
        if (cell.paragraphs) {
            text.className = 'table-paragraphs';
            for (const { start, length, align } of cell.paragraphs) {
                const block = document.createElement('div');
                layoutAlignment(block, align);
                appendRuns(block, start, start + length);
                if (start) text.append('\n');
                text.append(block);
            }
        } else appendRuns(text, 0, cell.text.length);
        return text;

        function appendRuns(parent, offset, end) {
            while (offset < end) {
                const run = runs[runIndex];
                if (run && run.start + run.length <= offset) {
                    runIndex++;
                    continue;
                }
                const styled = run && run.start <= offset;
                const next = Math.min(end, styled ? run.start + run.length : run?.start ?? end);
                const value = cell.text.slice(offset, next);
                if (styled || decorateRuns) {
                    const span = document.createElement('span');
                    span.textContent = value;
                    if (styled) {
                        const typography = run.format ? effectiveFormat(shape, run.format) : base;
                        layoutCharacters(span, { ...typography, color: run.color ?? '', bold: run.bold ?? cell.bold }, 'Calibri');
                    } else layoutCharacters(span, base);
                    parent.append(span);
                } else parent.append(value);
                offset = next;
            }
        }
    }

    function renderTable(shape, interactive) {
        const table = document.createElement('table');
        table.className = 'shape-table';
        table.setAttribute('aria-label', 'Slide table');
        table.style.fontSize = slidePoints(shape.fontSize);
        const columns = document.createElement('colgroup');
        const totalWidth = shape.table.columns.reduce((total, width) => total + width, 0);
        const totalHeight = shape.table.rows.reduce((total, row) => total + row.height, 0);
        for (const width of shape.table.columns) {
            const column = document.createElement('col');
            column.style.width = (width / totalWidth * 100) + '%';
            columns.append(column);
        }
        table.append(columns);
        const body = table.createTBody();
        for (const [row, data] of shape.table.rows.entries()) {
            const tr = body.insertRow();
            tr.style.height = (data.height / totalHeight * 100) + '%';
            for (const cell of data.cells) {
                const td = tr.insertCell();
                td.colSpan = cell.colSpan;
                td.rowSpan = cell.rowSpan;
                td.style.backgroundColor = cell.fill ?? '';
                if (cell.borderColors) {
                    for (const [index, side] of ['Left', 'Right', 'Top', 'Bottom'].entries()) {
                        td.style[`border${side}Color`] = cell.borderColors[index] ?? '';
                    }
                } else {
                    td.style.borderColor = cell.border ?? '';
                }
                td.append(renderCellText(shape, cell));
                if (!interactive) continue;
                td.tabIndex = -1;
                td.dataset.row = row;
                td.dataset.column = cell.column;
                td.setAttribute('aria-label', `Row ${row + 1}, column ${cell.column + 1}${cell.text ? ', ' + cell.text : ''}`);
                td.setAttribute('aria-keyshortcuts', 'Enter F2');
                td.title = 'Double-click or press Enter or F2 to edit. Type to replace.';
                td.addEventListener('focus', event => {
                    // A fast blur save may replace the canvas before the pointer's click.
                    if (cellDraft?.saving && event.relatedTarget === cellDraft.field) {
                        selectObject(shape);
                        selectCell(row, cell.column);
                    }
                });
                td.addEventListener('click', event => {
                    if (event.target === cellDraft?.field || !objects.get(shape)?.contains(td) ||
                        authoring && !cellDraft?.saving) return;
                    if (objectSelectionModifier(event, shape)) {
                        toggleObject(shape);
                        return;
                    }
                    selectObject(shape);
                    selectCell(row, cell.column, event.shiftKey);
                    td.focus({ preventScroll: true });
                });
                td.addEventListener('dblclick', event => {
                    if (event.target === cellDraft?.field || authoring || objectSelectionModifier(event, shape) ||
                        !objects.get(shape)?.contains(td)) return;
                    selectObject(shape);
                    selectCell(row, cell.column);
                    openCellEditor(undefined, selectedCellWord(td));
                });
            }
        }
        return table;
    }

    function canChangeTableLayout(shape) {
        return shape?.table?.canEdit && (!shape.table.textOnly ||
            shape.table.canSeparateObjects && deck.slides[index]?.slideId > 0);
    }

    function canSizeTable(shape) {
        return canChangeTableLayout(shape) && !shape.groupPath && !shape.groupMatrix &&
            !shape.drawing?.rotation && !shape.drawing?.flipHorizontal && !shape.drawing?.flipVertical &&
            shape.table.rows.every(row => row.cells.every(cell => cell.colSpan === 1 && cell.rowSpan === 1));
    }

    function tableAxisSize(shape, axis, at) {
        return axis === 'row' ? shape.table.rows[at].height : shape.table.columns[at];
    }

    function resizeTableAxis(shape, axis, at, size) {
        if (shape !== selectedShape || !mayEditTableLayout() || !canSizeTable(shape) || !Number.isFinite(size)) return;
        size = Math.max(1, Math.min(4096, size));
        if (Math.abs(size - tableAxisSize(shape, axis, at)) < .00008) return;
        void runEdit(axis === 'row' ? tableEdit('tableRowHeight', { row: at, height: size }) :
            tableEdit('tableColumnWidth', { column: at, width: size }));
    }

    function fitTableAxis(shape, axis, at) {
        const row = axis === 'row';
        const dimension = row ? 'height' : 'width';
        const scale = canvas.getBoundingClientRect()[dimension] / deck[dimension];
        if (!scale || !canSizeTable(shape)) return;
        const cells = objects.get(shape).querySelectorAll(`td[data-${axis}="${at}"] > div`);
        // Measure the rendered runs with their padding. Rows keep the current wrapping width.
        for (const text of cells) text.style[dimension] = 'max-content';
        let extent = 0;
        for (const text of cells) {
            const border = getComputedStyle(text.parentElement);
            const edge = parseFloat(row ? border.borderTopWidth : border.borderLeftWidth) || 0;
            extent = Math.max(extent, text.getBoundingClientRect()[dimension] + 2 * edge);
        }
        for (const text of cells) text.style[dimension] = '';
        if (extent > 0) resizeTableAxis(shape, axis, at, Math.ceil(extent / scale));
    }

    function addTableSeparators(box, shape) {
        for (const axis of ['row', 'column']) {
            const sizes = axis === 'row' ? shape.table.rows.map(row => row.height) : shape.table.columns;
            const total = sizes.reduce((sum, size) => sum + size, 0);
            let offset = 0;
            for (let at = 0; at < sizes.length - 1; at++) {
                offset += sizes[at];
                const line = document.createElement('span');
                line.dataset.tableAxis = axis;
                line.setAttribute('aria-hidden', 'true');
                line.style[axis === 'row' ? 'top' : 'left'] = offset / total * 100 + '%';
                line.addEventListener('click', event => {
                    if (!objectSelectionModifier(event, shape)) event.stopPropagation();
                });
                line.addEventListener('dblclick', event => {
                    if (selectAxis(event)) fitTableAxis(shape, axis, at);
                });
                line.addEventListener('pointerdown', event => {
                    if (selectAxis(event)) startTableResize(event, shape, axis, at);
                });
                box.append(line);
            }
        }

        function selectAxis(event) {
            if (event.button !== 0 || objectSelectionModifier(event, shape)) return false;
            event.stopPropagation();
            if (!mayAuthor() || busy(false) || !box.isConnected || selectedObjects.length > 1) return false;
            event.preventDefault();
            selectObject(shape);
            selectedCellElement()?.focus({ preventScroll: true });
            return true;
        }
    }

    function startTableResize(event, shape, axis, at) {
        const line = event.currentTarget;
        const row = axis === 'row';
        const dimension = row ? 'height' : 'width';
        const coordinate = row ? 'clientY' : 'clientX';
        const scale = canvas.getBoundingClientRect()[dimension] / deck[dimension];
        if (!scale) return;
        const original = tableAxisSize(shape, axis, at);
        line.setPointerCapture?.(event.pointerId);
        tableDrag = new AbortController();
        const { signal } = tableDrag;
        for (const type of ['pointermove', 'pointerup', 'pointercancel', 'lostpointercapture'])
            window.addEventListener(type, track, { signal });
        window.addEventListener('blur', cancel, { signal });
        window.addEventListener('keydown', key => {
            if (key.key !== 'Escape') return;
            key.preventDefault();
            cancel();
        }, { signal, capture: true });

        function cancel() {
            tableDrag.abort();
            tableDrag = undefined;
            line.style.transform = '';
            if (line.hasPointerCapture?.(event.pointerId)) line.releasePointerCapture(event.pointerId);
        }

        function track(next) {
            if (next.pointerId !== event.pointerId) return;
            const delta = next[coordinate] - event[coordinate];
            const size = Math.abs(delta) < 3 ? original : Math.max(1, Math.min(4096, original + delta / scale));
            if (next.type === 'pointermove') {
                line.style.transform = `translate${row ? 'Y' : 'X'}(${(size - original) * scale}px)`;
                return;
            }
            cancel();
            if (next.type === 'pointerup' && line.isConnected) resizeTableAxis(shape, axis, at, size);
        }
    }

    function chartGraphic({ chart, width, height }) {
        const charts = window.CellBridgeWorkbookCharts;
        // Use the same viewBox on the canvas, in thumbnails and when printing.
        // Enlarge small frames uniformly so the shared plot has room for its axes.
        const scale = Math.max(4 / 3, 132 / width, 100 / height);
        const plotWidth = Math.max(132, Math.min(width * scale, 4096));
        const plotHeight = Math.max(100, Math.min(height * scale, 4096));
        return charts?.chartGraphic(document.createDocumentFragment(), chart, plotWidth, plotHeight, {
            frame: true, savedLabel: 'Saved chart data', drawStatus: false
        });
    }

    function renderChart(box, shape, number, interactive) {
        const { chart } = shape;
        const graphic = chartGraphic(shape);
        box.classList.add('shape-chart');
        if (!graphic) {
            box.textContent = 'Chart data unavailable';
            return;
        }
        box.append(graphic);
        if (!interactive) return;
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'slide-chart-data';
        button.setAttribute('aria-haspopup', 'dialog');
        button.setAttribute('aria-label', chart.title ? 'Chart data for ' + chart.title : `View data for chart ${number + 1}`);
        button.title = 'Chart data';
        const label = document.createElement('span');
        label.setAttribute('aria-hidden', 'true');
        label.textContent = 'Chart data';
        button.append(label);
        button.addEventListener('click', () => {
            if (authoring || gesture || !canOpenSlidePanel()) return;
            selectObject(undefined);
            selectParagraph(undefined);
            showChartData(shape, button);
        });
        box.classList.add('chart-has-action');
        box.append(button);
    }

    function editableChartSeries(shape) {
        const ids = shape?.chartSeriesIds;
        if (Array.isArray(ids) && Array.isArray(shape.chart?.series) && ids.length === shape.chart.series.length &&
            ids.every(id => Number.isSafeInteger(id) && id >= 0) && new Set(ids).size === ids.length) return ids;
    }

    // Appearance permissions are indexed by rendered column, independently of native data series IDs.
    function seriesStyle(shape, index) {
        const permissions = shape?.chartSeriesEdits;
        const series = shape?.chart?.series?.[index];
        if (!series || !Number.isInteger(index) || index < 0) return;
        const style = {};
        if (Array.isArray(permissions?.colors) && permissions.colors.includes(index))
            style.color = window.CellBridgeWorkbookCharts.seriesColor(series, index).toUpperCase();
        if (shape.chart.kind === 'line' && Array.isArray(permissions?.lines) && permissions.lines.includes(index)) {
            style.dashed = Boolean(series.dashed);
            style.markers = Boolean(series.markers);
        }
        if (Object.keys(style).length) return style;
    }

    function seriesChanges() {
        const changes = {};
        for (const [key, initial] of Object.entries(chartDraft.expected)) {
            const field = seriesFields[key];
            const value = key === 'color' ? field.value.toUpperCase() : field.checked;
            if (value !== initial) changes[key] = value;
        }
        return changes;
    }

    function chartValue(slides, action) {
        const label = action.edit === 'chartLabel';
        if (!Number.isSafeInteger(action.slideId) || action.slideId <= 0 ||
            !Number.isSafeInteger(action.shape) || action.shape <= 0) return;
        const { shape } = historyShape(slides, action);
        if (action.edit === 'chartSeries') return seriesStyle(shape, action.series);
        if (!(label && action.point == null) && (!Number.isSafeInteger(action.point) || action.point < 0)) return;
        const position = editableChartSeries(shape)?.indexOf(action.series);
        if (!(position >= 0)) return;
        const permissions = shape.chartLabelEdits;
        if (label && action.point == null) {
            if (Array.isArray(permissions?.seriesNames) && permissions.seriesNames.includes(action.series))
                return shape.chart.series[position]?.name;
            return;
        }
        if (!Array.isArray(shape.chart.labels) || typeof shape.chart.labels[action.point] !== 'string') return;
        if (label) {
            if (permissions?.categorySeries === action.series && Array.isArray(permissions.categoryPoints) &&
                permissions.categoryPoints.includes(action.point)) return shape.chart.labels[action.point];
            return;
        }
        const values = shape.chart.series[position]?.values;
        const value = Array.isArray(values) ? values[action.point] : undefined;
        if (Number.isFinite(value) && parseChartPoint(String(value), false)?.significantDigits <= 15) return value;
    }

    const chartDecimalSeparator = new Intl.NumberFormat().formatToParts(1.1).find(part => part.type === 'decimal').value;
    const chartNumberFormat = /^0(?:\.(0{1,4}))?(%|"([^"]{1,12})")?$/;

    function chartPointText(value, percent) {
        if (!percent) return String(value);
        // Shift the decimal point in text to keep the raw number's round-trip precision.
        const [mantissa, exponent = '0'] = String(Math.abs(value)).split('e');
        const [whole, fraction = ''] = mantissa.split('.');
        const digits = whole + fraction;
        const decimal = whole.length + Number(exponent) + 2;
        const sign = value < 0 ? '-' : '';
        if (decimal <= 0 || decimal > 21) return sign + mantissa + 'e' + (Number(exponent) + 2);
        const shifted = digits.padEnd(decimal, '0');
        return sign + shifted.slice(0, decimal).replace(/^0+(?=\d)/, '') +
            (decimal < digits.length ? '.' + shifted.slice(decimal) : '');
    }

    function parseChartPoint(text, percent) {
        const number = text.trim().replace(chartDecimalSeparator, '.');
        const literal = percent && number.endsWith('%') ? number.slice(0, -1).trimEnd() : number;
        const parts = /^([+-]?)(\d*)(?:\.(\d*))?(?:e([+-]?\d+))?$/i.exec(literal);
        if (!parts || !(parts[2] || parts[3])) return;
        const [, sign, whole, fraction = '', exponent = '0'] = parts;
        const digits = (whole + fraction).replace(/^0+/, '');
        const significantDigits = digits.replace(/0+$/, '').length;
        const power = Number(exponent) - fraction.length - (percent ? 2 : 0);
        const value = Number(sign + (digits || '0') + 'e' + power);
        if (Number.isFinite(value) && Math.abs(value) <= 1e100 &&
            (!significantDigits || Math.abs(value) >= 2.2250738585072014e-308)) return { value, significantDigits };
    }

    function showChartData(shape, trigger) {
        chartView = { shape, slide: deck.slides[index], trigger, number: index };
        chartDraft = undefined;
        updateChartEditor();
        chartMessage('');
        renderChartData();
        openChartPanel();
        chartClose.focus();
    }

    function openChartPanel() {
        window.CellBridgePanel.open(chartDialog, chartView.trigger ?? canvas, {
            side: 'right', keepOpen: () => chartDraft?.saving || chartDraftDirty(),
        });
    }

    function currentChart() {
        return chartView?.slide === deck.slides[index] && chartView.slide.shapes.includes(chartView.shape);
    }

    function renderChartData() {
        const { shape, slide } = chartView;
        const { chart } = shape;
        const ids = mayAuthor() && editableChartSeries(shape);
        const slideId = slide.slideId;
        const canChange = ids && Number.isSafeInteger(slideId) && slideId > 0;
        let editable = false, editableLabels = false, editableStyles = false;
        const target = { slideId, shape: shape.id, groupPath: shape.groupPath };
        byId('chart-heading').textContent = chart.title || 'Chart data';
        chartView.editors = new Map();
        chartTable.replaceChildren();
        const header = chartTable.createTHead().insertRow();
        addHeading(header, 'col', 'Category');
        chart.series.forEach((series, i) => {
            const heading = addHeading(header, 'col', series.name, ids?.[i]);
            if (!mayAuthor() || !shape.chartSeriesEdits) return;
            const address = { ...target, edit: 'chartSeries', series: i };
            const expected = chartValue(deck.slides, address);
            if (!expected) return;
            editableStyles = true;
            const button = document.createElement('button');
            button.type = 'button';
            button.className = 'chart-series-edit';
            button.textContent = 'Style';
            button.setAttribute('aria-label', 'Edit series style, ' + series.name);
            button.style.setProperty('--series-color', window.CellBridgeWorkbookCharts.seriesColor(series, i));
            bindEditor(button, address, () => {
                chartDraft = { address, expected, button };
                byId('chart-series-name').textContent = series.name;
                for (const [key, field] of Object.entries(seriesFields)) {
                    field.parentElement.hidden = !(key in expected);
                    if (key === 'color') field.value = expected.color ?? '#000000';
                    else field.checked = expected[key] ?? false;
                }
                chartMessage('');
                updateChartEditor();
                seriesEditor.querySelector('input:enabled').focus();
            });
            heading.append(button);
        });
        const body = chartTable.createTBody();
        chart.labels.forEach((category, point) => {
            const row = body.insertRow();
            addHeading(row, 'row', category, shape.chartLabelEdits?.categorySeries, point);
            chart.series.forEach((series, seriesIndex) => {
                const value = series.values[point];
                const cell = row.insertCell();
                const formatted = value == null ? 'No value' :
                    window.CellBridgeWorkbookCharts.formatDataValue(value, chart.format, series.dataFormat);
                const nativeSeries = canChange ? ids[seriesIndex] : undefined;
                const address = { ...target, edit: 'chartPoint', series: nativeSeries, point };
                if (!canChange || !Number.isFinite(value) || chartValue(deck.slides, address) !== value) {
                    cell.textContent = formatted;
                    return;
                }
                editable = true;
                const format = chartNumberFormat.exec(series.dataFormat) ?? chartNumberFormat.exec(chart.format);
                const percent = format?.[2] === '%';
                const suffix = percent ? '%' : format?.[3] ?? '';
                const number = suffix ? formatted.slice(0, -suffix.length) : formatted;
                const exact = chartPointText(value, percent);
                const label = parseChartPoint(number, percent)?.value === value ? formatted :
                    exact.replace('.', chartDecimalSeparator) + suffix;
                addEditor(cell, address, series.name + ', ' + category, label, value, exact, percent);
            });
        });
        byId('chart-data-status').textContent = editable || editableLabels
            ? 'Select ' + (editable && editableLabels ? 'a value or label' : editable ? 'a value' : 'a label') +
                ' to edit. Enter or Tab saves.'
            : editableStyles ? 'Select Style to edit a series.' : 'Saved chart data. This chart is read-only.';

        function bindEditor(button, address, open) {
            // A successful save rebuilds the table. Follow the native address across that rebuild.
            button.dataset.chartKey = [address.edit, address.series, address.point].join('-');
            chartView.editors.set(button.dataset.chartKey, { button, open });
            button.addEventListener('click', () => {
                if (chartDraft) {
                    if (chartDraft.address.edit !== 'chartSeries') void applyChartEdit(button);
                } else if (mayAuthor() && currentChart()) open();
            });
        }

        function addHeading(row, scope, text, series, point) {
            const heading = document.createElement('th');
            heading.scope = scope;
            row.append(heading);
            const address = { ...target, edit: 'chartLabel', series, point };
            if (!canChange || series == null || chartValue(deck.slides, address) !== text) {
                heading.textContent = text;
                return heading;
            }
            editableLabels = true;
            addEditor(heading, address, scope === 'col' ? 'Series name' : 'Category label', text, text);
            return heading;
        }

        function addEditor(cell, address, title, display, expected, exact, percent) {
            const label = address.edit === 'chartLabel';
            const button = document.createElement('button');
            button.type = 'button';
            button.className = label ? 'chart-label-edit' : 'chart-point-edit';
            button.title = 'Edit ' + (label ? title.toLowerCase() : title);
            button.setAttribute('aria-label', button.title + ', ' + display);
            button.textContent = display;
            const slot = document.createElement('span');
            slot.className = 'chart-cell';
            slot.append(button);
            cell.append(slot);
            bindEditor(button, address, () => {
                chartDraft = { address, expected, exact, percent, button };
                chartField.setAttribute('aria-label', title + (percent ? ' (percent)' : ''));
                chartField.removeAttribute('aria-invalid');
                chartField.inputMode = label ? 'text' : 'decimal';
                chartField.maxLength = label ? 120 : 64;
                chartField.spellcheck = label;
                chartField.value = label ? expected : exact.replace('.', chartDecimalSeparator);
                slot.append(chartField);
                slot.toggleAttribute('data-percent', Boolean(percent));
                chartMessage('');
                updateChartEditor();
                chartField.focus();
                chartField.select();
            });
        }
    }

    function chartMessage(text, error = false) {
        const status = byId('chart-point-status');
        status.toggleAttribute('data-error', error);
        status.textContent = text;
    }

    function updateChartEditor() {
        const style = chartDraft?.address.edit === 'chartSeries';
        seriesEditor.hidden = !style;
        chartApply.hidden = !style;
        chartCancel.hidden = !chartDraft;
        chartClose.hidden = Boolean(chartDraft);
        chartApply.disabled = Boolean(chartDraft && (chartDraft.saving || !mayAuthor()));
        chartCancel.disabled = Boolean(chartDraft?.saving);
        chartField.readOnly = Boolean(chartDraft && (chartDraft.saving || !mayAuthor()));
        for (const [key, field] of Object.entries(seriesFields))
            field.disabled = !style || !(key in chartDraft.expected) || chartApply.disabled;
        for (const button of chartTable.querySelectorAll('button'))
            button.disabled = style || button === chartDraft?.button || Boolean(chartDraft && !chartDraft.saving && !mayAuthor());
        updateDraftWarning();
    }

    function finishChartEdit(message = '', next = chartDraft.button, refresh = false) {
        const { button } = chartDraft;
        chartDraft = undefined;
        chartField.remove();
        updateChartEditor();
        if (refresh || !mayAuthor()) renderChartData();
        chartMessage(message);
        if (!mayAuthor()) {
            chartClose.focus();
        } else if (next) {
            const editor = chartView.editors.get(next.dataset.chartKey);
            if (editor && next !== button) editor.open();
            else (editor?.button ?? (next.isConnected ? next : chartClose)).focus();
        }
    }

    async function applyChartEdit(next = chartDraft?.button) {
        if (!chartDraft || chartDraft.composing) return;
        if (chartDraft.saving) {
            // Focus can leave the field before the destination button receives its click.
            if (next !== chartDraft.button) chartDraft.next = next;
            return;
        }
        if (!mayAuthor()) return;
        if (!currentChart()) return chartMessage('Return to the original chart or cancel this edit.', true);
        const { address, expected, percent } = chartDraft;
        const label = address.edit === 'chartLabel';
        const style = address.edit === 'chartSeries';
        const noun = style ? 'Style' : label ? 'Label' : 'Value';
        if (!chartDraftDirty()) {
            finishChartEdit(noun + ' unchanged.', next);
            return;
        }
        const { slideId, shape, series, point } = address;
        const changes = style ? seriesChanges() : {};
        if (!style) {
            const text = chartField.value;
            if (next !== chartDraft.button && text === chartDraft.submitted) {
                chartField.focus();
                return;
            }
            const parsed = !label && parseChartPoint(text, percent);
            if (label ? !text.trim() || text.length > 120 || /[\p{Cc}\u2028\u2029]/u.test(text) :
                !parsed || parsed.significantDigits > 15) {
                chartMessage(label ? 'Enter a single line of text up to 120 characters.' :
                    'Enter a number in range with up to 15 significant digits.', true);
                chartField.setAttribute('aria-invalid', 'true');
                chartField.focus();
                return;
            }
            Object.assign(changes, { point, expected }, label ? { text } : { value: parsed.value });
        }
        const draft = chartDraft;
        draft.next = next;
        draft.saving = true;
        draft.submitted = style ? JSON.stringify(changes) : chartField.value;
        updateChartEditor();
        chartMessage('Saving ' + noun.toLowerCase() + '…');
        const saved = await runEdit({ kind: address.edit, shape, [address.edit]: { slideId, series, ...changes } });
        if (chartDraft !== draft) return;
        if (!saved) {
            chartDraft.saving = false;
            updateChartEditor();
            if (style && document.activeElement === document.body)
                (seriesEditor.querySelector('input:enabled') ?? chartCancel).focus();
            if (!style && (document.activeElement === document.body || chartTable.contains(document.activeElement)))
                chartField.focus();
            chartMessage(byId('notice').hidden ? 'The chart edit was not saved.' : byId('message').textContent, true);
            return;
        }
        const current = historyShape(deck.slides, address);
        chartView.shape = current.shape;
        chartView.slide = deck.slides[current.slide];
        chartView.trigger = canvas.children[chartView.slide.shapes.indexOf(current.shape)]?.querySelector('.slide-chart-data');
        openChartPanel();
        finishChartEdit(noun + ' saved.', draft.next, true);
    }

    function attachObject(box, shape, duplicateIds, number) {
        if (shape.id <= 0 || shape.table?.canEdit === false || duplicateIds.has(shape.id) ||
            shape.groupPath && !shape.table?.canEdit && !shape.groupTransform?.canMove && !shape.groupTransform?.canResize &&
            !canAddShapeText(shape) && shape.canEditTextBox !== true && !canEditGradient(shape) && !canFlip(shape)) return;
        const line = shape.drawing?.geometry === 'line';
        const label = shape.chart ? 'Chart' : shape.table ? 'Table' : line ? 'Line' :
            shape.drawing?.image != null ? 'Picture' : 'Shape';
        if (line) box.classList.add('shape-line');
        box.classList.add('selectable');
        if (!canTransform(shape, 'move')) box.classList.add('fixed-position');
        if (!line && canTransform(shape, 'move') && (shape.table || shape.paragraphs.length)) box.classList.add('movable');
        box.tabIndex = 0;
        box.setAttribute('aria-label', `${label} ${number + 1}`);
        if (shape.table?.textOnly && !canChangeTableLayout(shape)) {
            box.classList.add('text-only-table');
            box.setAttribute('aria-describedby', 'table-text-only');
        }
        const shortcuts = ['ContextMenu', 'Shift+F10'];
        if (canAddShapeText(shape)) {
            shortcuts.push('Enter');
            box.title = 'Double-click or start typing to add text.';
            box.addEventListener('dblclick', event => {
                if (!event.target.closest('textarea') && !objectSelectionModifier(event, shape)) beginShapeText(shape);
            });
        }
        if (canStyleLine(shape)) {
            shortcuts.push('Enter');
            box.title = 'Press Enter to edit line style.';
        }
        if (canEditPicture(shape)) {
            shortcuts.push('Enter');
            box.title = 'Press Enter for picture tools.';
        }
        if (canCopyObject(shape)) shortcuts.push('Control+c', 'Meta+c', 'Control+d', 'Meta+d');
        if (canSelectTogether(shape)) {
            box.setAttribute('aria-describedby', 'object-selection-hint');
            shortcuts.push('Shift+Space');
        }
        box.setAttribute('aria-keyshortcuts', shortcuts.join(' '));
        objects.set(shape, box);
        box.addEventListener('focusin', event => {
            if (authoring || event.target.closest('td, button')) return;
            if (event.target === box) {
                // Tab can reach a different object before Shift+Space adds it.
                if (!selectedObjects.length) selectObject(shape);
                selectParagraph(undefined);
            } else if (selectedObjects.length <= 1) selectObject(shape);
        });
        box.addEventListener('pointerdown', event => {
            if (event.target === cellDraft?.field || event.target.closest('button')) return;
            if (event.button === 0 && objectSelectionModifier(event, shape)) {
                event.preventDefault();
                return;
            }
            if (event.target.closest('textarea, td') && !(selectedObjects.length > 1 && selectedObjects.includes(shape))) return;
            startGesture(event, shape);
        });
        box.addEventListener('click', event => {
            if (authoring || event.target.closest('td, button')) return;
            if (objectSelectionModifier(event, shape)) {
                toggleObject(shape);
                return;
            }
            selectObject(shape);
            const field = event.target.closest('textarea');
            (field || box).focus({ preventScroll: true });
        });
    }

    function canAddShapeText(shape) {
        return shape?.canAddText === true && !shape.table && !shape.chart && shape.drawing?.geometry !== 'line' &&
            (!shape.paragraphs.length || shape.paragraphs.length === 1 &&
                !shape.paragraphs[0].readOnly && !shape.paragraphs[0].text);
    }

    function beginShapeText(shape, input) {
        const box = objects.get(shape);
        if (!box || !mayAuthor() || selectedObjects.length > 1 || !canAddShapeText(shape)) return;
        selectObject(shape);
        if (!shape.paragraphs.length) {
            // Until the first save there is no native paragraph to address.
            const paragraph = { text: '', readOnly: false, initial: true };
            prepareParagraph(shape, paragraph);
            shape.paragraphs.push(paragraph);
            const slide = deck.slides[index];
            const number = slide.shapes.indexOf(shape);
            box.classList.remove('decoration');
            if (canTransform(shape, 'move')) box.classList.add('movable');
            renderShapeText(box, slide, shape, number, false, true);
            const preview = thumbnails.get(thumbnailButton(index))?.preview.children[number];
            if (preview) renderShapeText(preview, slide, shape, number, true, false);
        }
        const paragraph = shape.paragraphs[0];
        const field = fields.get(paragraph);
        field.focus({ preventScroll: true });
        if (input) {
            field.setRangeText(input, 0, 0, 'end');
            edit({ target: field, data: input, inputType: 'insertText', timeStamp: performance.now() }, paragraph, [0, 0]);
        }
    }

    function paragraphLabel(slide, shape, number, paragraph, placeholder) {
        let label = placeholder;
        if (placeholder === 'Heading' || placeholder === 'Content') {
            const counterpart = slide.shapes.find(other => other !== shape && other.placeholder === placeholder && other.x !== shape.x);
            if (counterpart) label = `${shape.x < counterpart.x ? 'Left' : 'Right'} ${placeholder.toLowerCase()}`;
        }
        return label && shape.paragraphs.length === 1 ? label :
            `${label ?? `Text box ${number + 1}`}, paragraph ${paragraph + 1}`;
    }

    function renderShape(slide, shape, number, miniature, duplicateIds) {
        const editing = !miniature && !presenting && canEdit;
        const linked = presenting && !miniature && !shape.table && !shape.chart && safeWebAddress(shape.link);
        const box = document.createElement(linked ? 'a' : 'div');
        box.className = 'shape';
        if (linked) {
            box.href = box.title = shape.link;
            box.target = '_blank';
            box.rel = 'noopener noreferrer';
            if (!shape.paragraphs.some(paragraph => paragraph.text.trim()))
                box.setAttribute('aria-label', 'Open ' + shape.link + ' in a new tab');
        }
        if (shape.groupMatrix) box.classList.add('grouped');
        if (shape.chart != null) {
            // Retain the shape's position in the DOM even if its geometry is invalid.
            if (shape.width > 0 && shape.height > 0 &&
                [shape.x / deck.width, shape.y / deck.height, shape.width / deck.width, shape.height / deck.height]
                    .every(value => Number.isFinite(value * 100))) {
                layout(box, shape);
                renderChart(box, shape, number, !miniature && !presenting);
                if (editing && box.classList.contains('chart-has-action') && canEditObjectBounds(shape))
                    attachObject(box, shape, duplicateIds, number);
            } else box.hidden = true;
            return box;
        }
        layout(box, shape);
        if (editing) attachObject(box, shape, duplicateIds, number);
        if (shape.table) {
            const interactive = editing && objects.has(shape) && shape.table.canEdit;
            box.append(renderTable(shape, interactive));
            if (interactive && canSizeTable(shape)) addTableSeparators(box, shape);
            return box;
        }
        const drawing = renderDrawing(shape, editing && objects.has(shape));
        if (drawing) box.append(drawing);
        if (!miniature && !presenting && shape.drawing?.image != null) findLines.set(shape, box);
        if (!shape.paragraphs.length) {
            box.classList.add('decoration');
            return box;
        }
        renderShapeText(box, slide, shape, number, miniature, editing);
        return box;
    }

    function layoutTextBox(text, shape) {
        const { textBox } = shape;
        text.toggleAttribute('data-new-text', Boolean(shape.paragraphs[0]?.initial));
        text.toggleAttribute('data-no-wrap', textBox?.wrap === false);
        for (const field of text.querySelectorAll('textarea')) field.wrap = textBox?.wrap === false ? 'off' : 'soft';
        if (!textBox) return;
        text.style.inset = [textBox.top, textBox.right, textBox.bottom, textBox.left].map(slidePoints).join(' ');
        text.style.justifyContent = { ctr: 'safe center', b: 'safe end', just: 'space-between', dist: 'space-around' }[textBox.anchor] ?? '';
    }

    function renderShapeText(box, slide, shape, number, miniature, editing) {
        const text = document.createElement('div');
        text.className = 'shape-text';
        box.append(text);
        const placeholder = typeof shape.placeholder === 'string' && Object.hasOwn(placeholderPrompts, shape.placeholder)
            ? shape.placeholder : shape.id === -1 ? 'Title' : shape.id === -2 ? 'Body' : undefined;
        shape.paragraphs.forEach((paragraph, p) => {
            if (editing && !paragraph.readOnly) {
                const label = paragraphLabel(slide, shape, number, p, placeholder);
                const prompt = placeholder && p !== 0 ? '' : placeholderPrompts[placeholder] ?? 'Click to add text';
                text.append(editor(shape, paragraph, label, prompt));
                box.classList.add('editable');
            } else {
                const line = document.createElement('p');
                line.textContent = paragraph.text;
                layoutText(line, paragraph);
                if (miniature) previews.set(paragraph, line);
                if (editing) line.title = 'Read-only paragraph';
                text.append(line);
            }
            if (!miniature && !presenting) findLines.set(paragraph, text.lastElementChild);
        });
        layoutTextBox(text, shape);
        if (box.classList.contains('editable')) {
            // A virtual placeholder can become selectable without replacing its editor.
            const focusText = event => {
                if (event.type !== (objects.has(shape) ? 'dblclick' : 'click') || authoring ||
                    selectedObjects.length > 1 || objectSelectionModifier(event, shape)) return;
                if (event.target === box || event.target === text) nearestField(shape, event)?.focus();
            };
            if (!objects.has(shape)) box.addEventListener('click', focusText);
            box.addEventListener('dblclick', focusText);
        }
    }

    function duplicateShapeIds(slide) {
        const ids = new Set(), duplicates = new Set();
        for (const { id } of slide.shapes) {
            if (ids.has(id)) duplicates.add(id);
            ids.add(id);
        }
        return duplicates;
    }

    function render(target, slide, miniature) {
        target.replaceChildren();
        target.style.backgroundColor = slide.background ?? '';
        target.style.backgroundImage = backgroundGradient(slide.backgroundGradient);
        const duplicateIds = !miniature && !presenting && canEdit ? duplicateShapeIds(slide) : undefined;
        slide.shapes.forEach((shape, number) => target.append(renderShape(slide, shape, number, miniature, duplicateIds)));
    }

    function addThumbnail(slide, number) {
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'thumbnail';
        const label = document.createElement('span');
        label.className = 'thumbnail-number';
        const prefix = document.createElement('span');
        prefix.className = 'thumbnail-number-prefix';
        prefix.textContent = 'Slide ';
        const numberText = document.createTextNode(`${number + 1} `);
        label.append(prefix, numberText);
        const preview = document.createElement('span');
        preview.className = 'slide';
        preview.setAttribute('aria-hidden', 'true');
        button.append(label, preview);
        updateThumbnailSection(button, slide);
        const thumbnail = { slide, number, numberText, preview, visible: undefined, rendered: false };
        button.addEventListener('click', () => { if (!authoring || cellDraft?.leaving) selectSlide(thumbnail.number); });
        rail.insertBefore(button, rail.children[number] ?? null);
        thumbnails.set(button, thumbnail);
        if (!thumbnailObserver) updateThumbnail(button);
        else if (!pageAway) thumbnailObserver.observe(button);
    }

    function updateThumbnailSection(button, slide) {
        const name = slide.sectionName || (slide.canRenameSection === true ? 'Unnamed section' : '');
        let label = button.querySelector('.thumbnail-section');
        if (!name) {
            label?.remove();
            return;
        }
        if (!label) {
            label = document.createElement('span');
            label.className = 'thumbnail-section';
            button.append(label);
        }
        if (label.textContent !== name) label.textContent = name;
    }

    function thumbnailButton(number) {
        return sectionDraft?.number === number ? sectionDraft.button : rail.children[number];
    }

    function canRenameSection(slide) {
        return slide?.canRenameSection === true && !deck.slideManagementReadOnly && mayAuthor() &&
            Number.isSafeInteger(slide.slideId) && slide.slideId > 0;
    }

    function renameSection(button) {
        const thumbnail = thumbnails.get(button);
        if (!thumbnail || sectionDraft || composingField || notesCompositionSlide != null ||
            !canRenameSection(thumbnail.slide) || !canOpenSlidePanel()) return;
        const { number, slide } = thumbnail;
        if (historySlide(deck.slides, slide.slideId) !== number) return;
        if (number !== index) selectSlide(number);
        revealThumbnail();
        // Keep the text field outside the draggable button and in the same slot in the rail.
        const row = document.createElement('div');
        row.className = 'section-editor';
        const field = document.createElement('input');
        field.id = 'section-name';
        field.setAttribute('aria-label', 'Section name');
        field.maxLength = 256;
        field.value = slide.sectionName ?? '';
        field.autocomplete = 'off';
        const draft = sectionDraft = { field, initial: field.value, button, slide, number };
        button.replaceWith(row);
        row.append(button, field);
        field.addEventListener('input', updateDraftWarning);
        field.addEventListener('keydown', event => {
            if (event.isComposing || event.keyCode === 229 || !['Enter', 'Escape'].includes(event.key)) return;
            event.preventDefault();
            finish(event.key === 'Enter', true);
        });
        field.addEventListener('blur', event => finish(true, !event.relatedTarget));
        field.focus();
        field.select();

        function finish(commit, restoreFocus) {
            if (sectionDraft !== draft) return;
            const text = field.value;
            sectionDraft = undefined;
            row.replaceWith(button);
            updateDraftWarning();
            if (restoreFocus) button.focus({ preventScroll: true });
            if (!commit || text === draft.initial || !text.trim()) return;
            const edit = { kind: 'renameSection', slide: number, slideId: slide.slideId, text };
            if (deck.slides[number] !== slide || !canRenameSection(slide) || (slide.sectionName ?? '') !== draft.initial) {
                recoveryAuthoring = recoveryCommand(edit, { ...slide, sectionName: draft.initial });
                session.setRecoveryNeeded(true);
                showError('The section changed while you were editing. Copy your proposed name before reloading.', false);
                return;
            }
            void runEdit(edit);
        }
    }

    function updateThumbnail(button) {
        const thumbnail = thumbnails.get(button);
        if (!thumbnail) return;
        const { slide, preview, visible, rendered } = thumbnail;
        const show = !thumbnailObserver || visible || button.hasAttribute('aria-current');
        if (show === rendered) return;

        if (show) render(preview, slide, true);
        else clearThumbnailPreview(thumbnail);
        thumbnail.rendered = show;
    }

    function clearThumbnailPreview({ slide, preview }) {
        preview.replaceChildren();
        preview.style.backgroundColor = '';
        preview.style.backgroundImage = '';
        for (const shape of slide.shapes) {
            for (const paragraph of shape.paragraphs) previews.delete(paragraph);
        }
    }

    function observeThumbnailVisibility(entries) {
        if (pageAway) return;
        for (const { target, isIntersecting } of entries) {
            const thumbnail = thumbnails.get(target);
            if (!thumbnail) continue;
            thumbnail.visible = isIntersecting;
            updateThumbnail(target);
        }
    }

    function clearThumbnails() {
        clearThumbnailDrag();
        thumbnailObserver?.disconnect();
        thumbnails.clear();
        rail.replaceChildren();
    }

    function revealThumbnail() {
        const selected = thumbnailButton(index);
        if (pageAway || presenting || !selected || !rail.clientWidth || !rail.clientHeight) return;
        const railBounds = rail.getBoundingClientRect();
        const bounds = selected.getBoundingClientRect();
        const left = railBounds.left + rail.clientLeft;
        const top = railBounds.top + rail.clientTop;
        const dx = bounds.left < left ? bounds.left - left : Math.max(0, bounds.right - left - rail.clientWidth);
        const dy = bounds.top < top ? bounds.top - top : Math.max(0, bounds.bottom - top - rail.clientHeight);
        if (dx) rail.scrollLeft += dx;
        if (dy) rail.scrollTop += dy;
    }

    function updateUnsupported(slide) {
        byId('unsupported').hidden = !slide?.hasUnsupportedContent &&
            !(canEdit && slide?.shapes.some(shape => shape.paragraphs.some(p => p.readOnly) || shape.table?.canEdit === false));
    }

    function selectSlide(number, reveal = true, { keepCanvas = false, keepThumbnails = false } = {}) {
        cancelDrawing?.();
        window.CellBridgeMenu?.close();
        if (!paintDraftDirty()) closePaintTools();
        if (!keepCanvas) {
            // Keyboard and programmatic navigation can replace a focused cell without a blur.
            if (cellDraft && !cellDraft.saving) {
                const { field, submitted, command, slide } = cellDraft;
                if (field.value !== submitted) void commitCellEditor(cellDraft);
                if (cellDraft && !cellDraft.saving) {
                    recoveryAuthoring = recoveryCommand({ ...command, text: field.value }, slide);
                    session.setRecoveryNeeded(true);
                    closeCellEditor(cellDraft, false);
                }
            }
            cancelGesture();
            selectObject(undefined);
            objects.clear();
        }
        const count = deck.slides.length;
        index = Math.max(0, Math.min(number, count - 1));
        const slide = deck.slides[index];
        const previous = rail.querySelector('[aria-current]');
        const selected = thumbnailButton(index);
        if (previous !== selected) previous?.removeAttribute('aria-current');
        selected?.setAttribute('aria-current', 'true');
        // A retained preview can stay until its first observer entry arrives.
        if (previous !== selected && (!keepThumbnails || thumbnails.get(previous)?.visible !== undefined)) {
            updateThumbnail(previous);
        }
        updateThumbnail(selected);
        if (reveal && !presenting && selected && previous !== selected) {
            if (rail.contains(document.activeElement)) selected.focus({ preventScroll: true });
            revealThumbnail();
        }
        byId('position').value = count ? `Slide ${index + 1} of ${count}` : 'No slides';
        byId('zoom').disabled = !count;
        updateUnsupported(slide);
        byId('empty').hidden = !!count;
        canvas.hidden = !count;
        canvas.setAttribute('aria-label', 'Slide ' + (index + 1));
        if (!keepCanvas) {
            selectParagraph(undefined);
            fields.clear();
            findLines.clear();
            typing = null;
            if (slide) render(canvas, slide, false);
            else canvas.replaceChildren();
        }
        updateFormatControls();
        updateAuthoringControls();
        updateNotesPane();
        if (!findBar.hidden) showFindMatch();
    }

    function mayAuthor() {
        return canEdit && !presenting && !authoring && !choosingImage && !failure?.conflict && !session.recoveryMessage;
    }

    function mayMoveSlide() {
        return mayAuthor() && !deck.slideManagementReadOnly && deck.slides.length > 1;
    }

    const slideCommands = {
        append: 'Add slide at end',
        earlier: 'Move slide earlier',
        later: 'Move slide later',
        slideDuplicate: 'Duplicate slide',
        slideDelete: 'Delete slide',
    };

    function slideActionAvailable(kind) {
        if (!mayAuthor() || deck.slideManagementReadOnly) return false;
        const count = deck.slides.length;
        if (!count) return false;
        if (kind === 'earlier') return index > 0;
        if (kind === 'later') return index + 1 < count;
        if (kind === 'slideDelete') return count > 1;
        return (kind === 'append' || kind === 'slideDuplicate') && count < 256;
    }

    function slideMenuItem(kind, run = () => slideAction(kind)) {
        return { label: slideCommands[kind], run, disabled: !slideActionAvailable(kind), destructive: kind === 'slideDelete' };
    }

    function slideAction(kind) {
        if (!slideActionAvailable(kind)) return;
        if (kind === 'earlier' || kind === 'later') moveSlide(index, index + (kind === 'earlier' ? -1 : 1));
        else if (kind === 'append') void insertSlide({ slide: deck.slides.length - 1 });
        else void runEdit({ kind });
    }

    function isContextMenuKey(event) {
        return !event.defaultPrevented && !event.isComposing && !event.repeat &&
            !event.altKey && !event.ctrlKey && !event.metaKey &&
            (event.key === 'ContextMenu' || event.shiftKey && event.key === 'F10');
    }

    function thumbnailMenuIcon(path) {
        const svg = svgElement('svg', { viewBox: '0 0 24 24', 'aria-hidden': 'true' });
        svg.append(svgElement('path', { d: path }));
        return svg;
    }

    function showThumbnailMenu(event) {
        const menu = window.CellBridgeMenu;
        const anchor = event.target.closest('.thumbnail');
        if (!menu || !anchor || !deck || presenting || authoring) return;
        const number = [...rail.children].indexOf(anchor);
        const slide = deck.slides[number];
        if (!slide) return;
        if (number !== index) selectSlide(number, false);
        anchor.focus({ preventScroll: true });

        const onSlide = run => () => {
            if (anchor.isConnected && rail.children[index] === anchor && deck.slides[index] === slide) run();
        };
        const commands = [
            ['slideDuplicate', duplicateSlideButton.querySelector('svg')],
            ['earlier', thumbnailMenuIcon('M12 19V5m-6 6 6-6 6 6')],
            ['later', thumbnailMenuIcon('M12 5v14m-6-6 6 6 6-6')],
            ['slideDelete', deleteSlideButton.querySelector('svg')],
        ];
        const items = [
            { label: 'New slide', icon: newSlideButton.querySelector('svg'), run: onSlide(() => insertSlide()),
                disabled: newSlideButton.disabled, title: newSlideButton.title, shortcut: commandModifier + 'M' },
            { label: 'New slide with layout', icon: thumbnailMenuIcon('M3 5h13v14H3zM3 9h13m-7 0v10M20 3v6m-3-3h6'),
                run: onSlide(() => showSlideLayouts(anchor)), disabled: layoutButton.disabled },
            { label: 'Change slide layout', icon: changeLayoutButton.querySelector('svg'),
                run: onSlide(() => showSlideLayouts(anchor, undefined, true)), disabled: changeLayoutButton.disabled,
                title: changeLayoutButton.title },
            null,
            ...commands.map(([kind, icon]) => ({
                ...slideMenuItem(kind, onSlide(() => slideAction(kind))), icon,
                ...(kind === 'slideDuplicate' && { shortcut: commandModifier + 'D' }),
            })),
            null,
            ...slideContentMenuItems(onSlide),
            null,
            { label: 'Present from here', icon: presentButton.querySelector('svg'), run: onSlide(present),
                disabled: presentButton.disabled },
        ];
        menu.open({ anchor, event, id: 'slide-context-menu', label: `Slide ${number + 1} actions`, items });
    }

    function moveSlide(source, target) {
        if (!mayMoveSlide() || source < 0 || target < 0 || target >= deck.slides.length || source === target) return;
        void runEdit({ kind: 'slideMove', slide: source, target });
    }

    function clearThumbnailDrop() {
        thumbnailDrop?.removeAttribute('data-drop');
        thumbnailDrop = undefined;
    }

    function clearThumbnailDrag() {
        clearThumbnailDrop();
        thumbnailDrag?.removeAttribute('data-dragging');
        thumbnailDrag = undefined;
    }

    function thumbnailDestination(event, button) {
        const bounds = button.getBoundingClientRect();
        const horizontal = getComputedStyle(rail).display === 'flex';
        const after = horizontal ? event.clientX > bounds.left + bounds.width / 2 :
            event.clientY > bounds.top + bounds.height / 2;
        const source = [...rail.children].indexOf(thumbnailDrag);
        const gap = [...rail.children].indexOf(button) + Number(after);
        return { source, target: gap > source ? gap - 1 : gap, after };
    }

    function updateAuthoringControls() {
        const count = deck?.slides.length ?? 0;
        const enabled = mayAuthor();
        const slideManagementEnabled = enabled && !deck?.slideManagementReadOnly;
        layoutButton.disabled = newSlideButton.disabled = !slideManagementEnabled || count >= 256;
        const hasLayout = deck?.slides[index]?.canChangeLayout;
        changeLayoutButton.disabled = !slideManagementEnabled || !hasLayout;
        changeLayoutButton.title = !hasLayout && count
            ? 'Open this slide in PowerPoint to change its layout.'
            : 'Change the layout of this slide and keep its content.';
        newSlideButton.title = index + 1 < count
            ? 'Insert a slide after this one.'
            : 'Add a slide at the end.';
        const navigatingBlocked = Boolean(authoring && !cellDraft?.leaving);
        byId('previous').disabled = navigatingBlocked || index === 0;
        byId('next').disabled = navigatingBlocked || index + 1 >= count;
        presentButton.disabled = !count || Boolean(authoring);
        findButton.disabled = !deck || Boolean(authoring);
        findText.readOnly = Boolean(authoring);
        slideActions.disabled = !enabled || !count;
        duplicateSlideButton.disabled = !slideActionAvailable('slideDuplicate');
        deleteSlideButton.disabled = !slideActionAvailable('slideDelete');
        const movable = slideManagementEnabled && count > 1;
        for (const [button, { slide }] of thumbnails) {
            button.draggable = movable;
            const shortcuts = ['ContextMenu', 'Shift+F10'];
            const section = button.lastElementChild;
            if (section.classList.contains('thumbnail-section')) {
                const editable = canRenameSection(slide);
                section.toggleAttribute('data-editable', editable);
                section.title = section.textContent + (editable ? ' · Double-click or press F2 to rename' : '');
                if (editable) shortcuts.push('F2');
            }
            if (!newSlideButton.disabled) shortcuts.push('Control+m', 'Meta+m', 'Control+d', 'Meta+d');
            if (movable) {
                button.title = 'Drag or press Shift and an arrow key to move.';
                shortcuts.push('Shift+ArrowUp', 'Shift+ArrowDown', 'Shift+ArrowLeft', 'Shift+ArrowRight');
            } else button.removeAttribute('title');
            button.setAttribute('aria-keyshortcuts', shortcuts.join(' '));
        }
        for (const id of ['insert-text-box', 'insert-shape', 'insert-image', 'insert-table']) {
            byId(id).disabled = !enabled || !count;
        }
        drawButton.disabled = !enabled || !count || peerRefreshPending || savingText || Boolean(savingNotes);
        if (drawButton.disabled) cancelDrawing?.();
        const multiple = selectedObjects.length > 1;
        const editingReason = !deck ? 'Load a presentation first.' : !canEdit ? 'This presentation is read-only.' :
            presenting ? 'Exit the slideshow to edit.' : 'Editing is temporarily unavailable.';
        linkButton.disabled = !enabled || selectedShape?.canEditLink !== true;
        linkButton.classList.toggle('has-link', Boolean(selectedShape?.link));
        duplicateObjectButton.disabled = !enabled || !canCopyObject(selectedShape);
        duplicateObjectButton.title = !enabled ? editingReason : duplicateObjectButton.disabled ? copyUnavailable :
            'Duplicate object (Ctrl or Cmd + D).';
        objectActions.disabled = !enabled || !(canCopyObject(selectedShape) || canArrange() || canEditObjectBounds(selectedShape) ||
            canAddShapeText(selectedShape) || selectedShape?.canEditTextBox === true ||
            canFlip(selectedShape) || canEditGradient(selectedShape));
        objectActions.title = enabled ? arrangeTooltip() : editingReason;
        lineStyleButton.hidden = !canStyleOutline(selectedShape);
        lineStyleButton.disabled = !enabled || lineStyleButton.hidden;
        if (!lineStyleButton.hidden) {
            const label = lineStyleButton.querySelector('span');
            const name = outlineStyleLabel(selectedShape);
            if (label.textContent !== name) {
                label.textContent = name;
                lineStyleButton.title = selectedShape.drawing.geometry === 'line' ? 'Line width, dashes and arrowheads' :
                    'Shape outline width and dash pattern';
            }
        }
        const slide = deck?.slides[index];
        for (const button of paintButtons) {
            const kind = button.dataset.slidePaint;
            const [label, , readColor] = paintChoices[kind];
            const available = slide && canPaint(kind, selectedShape);
            const gradient = available && kind === 'shapeFill' && selectedShape.drawing?.gradient;
            const current = gradient ? gradient.stops[0].color.slice(0, 7) : available && readColor(selectedShape, slide);
            button.disabled = !enabled || !available;
            button.title = !enabled ? editingReason : !available ? label + ' · Select an editable shape.' :
                gradient ? label + ' · Linear gradient' : label;
            button.style.setProperty('--paint-color', colorHex.test(current) ? current : '');
            button.toggleAttribute('data-empty', !colorHex.test(current));
        }
        if (paintEdit && !paintDraftDirty() && (!enabled || paintEdit.slide !== deck.slides[index] ||
            paintEdit.version !== version || paintEdit.shape && paintEdit.shape !== selectedShape)) closePaintTools(true);
        alignObjects.disabled = !enabled || !multiple || savingText;
        alignObjects.title = !enabled ? editingReason : savingText ? 'Wait for the save to finish.' :
            multiple ? 'Align selected objects' : selectedShape && !canSelectTogether(selectedShape) ?
                'This object cannot be aligned with other objects.' : 'Shift-click to select at least two movable objects.';
        const countLabel = multiple ? `${selectedObjects.length} selected` : '';
        if (objectSelectionCount.textContent !== countLabel) objectSelectionCount.textContent = countLabel;
        objectFrame?.querySelectorAll('button, input').forEach(button => {
            button.disabled = !enabled || multiple && savingText;
        });
        updatePictureTools();
        updateTableControls();
        updateTextTools();
    }

    const directions = {
        nw: 'top left', n: 'top', ne: 'top right', e: 'right',
        se: 'bottom right', s: 'bottom', sw: 'bottom left', w: 'left',
    };

    function validLineSize(width, height) {
        // At least one extent must stay positive after PowerPoint rounds to EMUs.
        return width >= 0 && height >= 0 && Math.max(width, height) * emuPerPoint > .5;
    }

    function validObjectSize(shape) {
        return shape.drawing?.geometry === 'line' ? validLineSize(shape.width, shape.height) :
            shape.width > 0 && shape.height > 0;
    }

    function canTransform(shape, edge) {
        if (shape.chart) {
            const permission = shape.chartTransform;
            if (edge === 'move') return permission?.canMove === true;
            // Pulling the top or left edge also moves the frame's origin.
            return edge !== 'rotate' && permission?.canResize === true &&
                (permission.canMove || !/[nw]/.test(edge));
        }
        if (shape.table?.textOnly) return edge === 'move' && canChangeTableLayout(shape);
        if (edge === 'rotate') return shape.drawing?.canRotate === true && !shape.groupPath;
        return edge === 'move' ? !shape.groupPath || shape.groupTransform?.canMove :
            !shape.table && validObjectSize(shape) && (!shape.groupPath || shape.groupTransform?.canResize);
    }

    function canSelectTogether(shape) {
        return Number.isInteger(shape.id) && shape.id > 0 && !shape.groupPath && !shape.groupMatrix &&
            shape.chart == null && !shape.table?.textOnly && shape.table?.canEdit !== false &&
            validObjectSize(shape) && boundsKeys.every(key => Number.isFinite(shape[key]));
    }

    function objectSelectionModifier(event, shape) {
        // Shift-click within the active table still extends the cell selection.
        return event.ctrlKey || event.metaKey ||
            event.shiftKey && !shape.table?.textOnly && !(shape === selectedShape && event.target.closest('td[data-row]'));
    }

    function toggleObject(shape) {
        if (!mayAuthor() || composingField || gesture || !canSelectTogether(shape)) return;
        const next = selectedObjects.includes(shape) ? selectedObjects.filter(object => object !== shape) :
            [...selectedObjects.filter(canSelectTogether), shape];
        if (next.length > objectSelectionLimit) {
            objectSelectionCount.textContent = `Select up to ${objectSelectionLimit} objects`;
            return;
        }
        objects.get(shape).focus({ preventScroll: true });
        selectObjects(next);
    }

    function selectObject(shape) {
        selectObjects(shape ? [shape] : []);
    }

    function selectObjects(shapes) {
        if (shapes.length === selectedObjects.length && shapes.every((shape, i) => shape === selectedObjects[i])) return;
        if (pictureDraft && !pictureDraft.saving && !pictureDraftDirty()) closePictureEdit(false);
        if (pictureDraft?.drag) {
            pictureDraft.crop = pictureDraft.drag.initial;
            pictureDraft.drag = undefined;
            updateDraftWarning();
        }
        cancelGesture();
        cornerDrag?.cancel();
        const wasMultiple = selectedObjects.length > 1;
        for (const shape of selectedObjects) {
            const box = objects.get(shape);
            box.removeAttribute('data-selected');
            box.removeAttribute('data-multi-selected');
        }
        objectFrame?.remove();
        objectFrame = undefined;
        selectedObjects = shapes;
        const multiple = shapes.length > 1;
        selectedShape = multiple ? undefined : shapes[0];
        const hadCell = Boolean(activeCell);
        activeCell = cellAnchor = undefined;
        if (multiple !== wasMultiple) {
            for (const field of fields.values()) {
                field.readOnly = multiple || Boolean(authoring);
                field.tabIndex = multiple ? -1 : 0;
            }
        }
        if (activeParagraph && !selectedShape?.paragraphs.includes(activeParagraph)) selectParagraph(undefined);
        if (shapes.length) {
            for (const shape of shapes) {
                objects.get(shape).dataset.selected = '';
                objects.get(shape).toggleAttribute('data-multi-selected', multiple);
                if (multiple) {
                    for (const cell of objects.get(shape).querySelectorAll('[data-cell-selected]'))
                        cell.removeAttribute('data-cell-selected');
                }
            }
            objectFrame = document.createElement('div');
            objectFrame.className = 'object-frame';
            objectFrame.toggleAttribute('data-multi', multiple);
            if (Number.isFinite(selectedShape?.drawing?.cornerRadius))
                objectFrame.append(cornerHandle(selectedShape));
            layoutFrame(multiple ? selectionBounds(shapes) : selectedShape);
            if (multiple) addHandle(shapes[0], 'move', 'Move selected objects');
            else if (canTransform(selectedShape, 'move')) addHandle(selectedShape, 'move', 'Move selected object');
            if (!multiple && canTransform(selectedShape, 'e')) {
                if (selectedShape.drawing?.geometry === 'line') {
                    // The frame rotates with the line. Account for reflected endpoints separately.
                    const { flipHorizontal, flipVertical } = selectedShape.drawing;
                    objectFrame.dataset.line = '';
                    addHandle(selectedShape, (flipVertical ? 's' : 'n') + (flipHorizontal ? 'e' : 'w'), 'Resize line start');
                    addHandle(selectedShape, (flipVertical ? 'n' : 's') + (flipHorizontal ? 'w' : 'e'), 'Resize line end');
                } else {
                    for (const [edge, name] of Object.entries(directions))
                        if (canTransform(selectedShape, edge)) addHandle(selectedShape, edge, 'Resize ' + name);
                }
            }
            if (!multiple && canTransform(selectedShape, 'rotate')) addHandle(selectedShape, 'rotate', 'Rotate object');
            canvas.append(objectFrame);
            if (selectedShape?.table?.canEdit) {
                const firstRow = selectedShape.table.rows.findIndex(row => row.cells.length > 0);
                const firstCell = selectedShape.table.rows[firstRow]?.cells[0];
                if (firstCell) activeCell = cellAnchor = cellAt(firstRow, firstCell.column);
            }
        }
        updateAuthoringControls();
        if (hadCell || activeCell) updateFormatControls(true);

        function addHandle(shape, edge, label) {
            const button = document.createElement('button');
            button.type = 'button';
            button.className = 'object-handle';
            button.dataset.handle = edge;
            button.setAttribute('aria-label', label);
            button.title = label + ' with the pointer or arrow keys';
            if (edge === 'move' || edge === 'rotate') {
                const rotate = edge === 'rotate';
                button.title += rotate ? '. Hold Shift for 15° steps. Click to turn 90° clockwise.'
                    : '. Hold Alt while dragging to bypass snapping.';
                const icon = svgElement('svg', { viewBox: '0 0 24 24', 'aria-hidden': 'true' });
                icon.append(svgElement('path', {
                    d: rotate ? 'M20 3v6h-6M20 9a8.5 8.5 0 1 0 .2 6'
                        : 'M12 2v20M2 12h20m-16-4-4 4 4 4m12-8 4 4-4 4M8 6l4-4 4 4m-8 12 4 4 4-4',
                }));
                button.append(icon);
                if (rotate) button.addEventListener('click', event => {
                    if (event.detail === 0) turnObject(shape, 90);
                });
            }
            button.addEventListener('pointerdown', event => startGesture(event, shape, edge));
            objectFrame.append(button);
        }
    }

    function cornerHandle(shape) {
        const slider = document.createElement('input');
        slider.type = 'range';
        slider.min = '0';
        slider.max = '50';
        slider.step = 'any';
        slider.value = shape.drawing.cornerRadius;
        slider.dataset.handle = 'radius';
        slider.setAttribute('aria-label', 'Corner radius');
        slider.title = 'Corner radius · Drag or use the arrow keys';
        const rect = objects.get(shape).querySelector('.shape-drawing > rect');
        const original = shape.drawing.cornerRadius;
        const preview = value => {
            slider.setAttribute('aria-valuetext', +value.toFixed(2) + '% of the shorter side');
            rect?.setAttribute('rx', Math.min(shape.width, shape.height) * value / 100);
        };
        preview(original);
        const stopDrag = () => {
            if (cornerDrag?.slider !== slider) return;
            cornerDrag.controller.abort();
            cornerDrag = undefined;
        };
        const reset = () => {
            stopDrag();
            slider.value = original;
            preview(original);
        };
        const commit = async () => {
            stopDrag();
            if (authoring || !slider.isConnected) return;
            const cornerRadius = +slider.valueAsNumber.toFixed(3);
            if (shape !== selectedShape || cornerRadius === original || !mayAuthor() ||
                !await runEdit({ kind: 'cornerRadius', shape: shape.id, cornerRadius })) reset();
        };
        slider.addEventListener('pointerdown', event => {
            if (event.button !== 0 || cornerDrag || !mayAuthor()) return;
            const controller = new AbortController();
            cornerDrag = { slider, controller, cancel: reset };
            const { signal } = controller;
            // Let the native range thumb own capture. A normal release can lose
            // capture before the browser dispatches change.
            const finish = next => {
                if (next.pointerId !== event.pointerId) return;
                if (next.type === 'pointerup') void commit();
                else reset();
            };
            for (const type of ['pointerup', 'pointercancel', 'lostpointercapture'])
                window.addEventListener(type, finish, { signal, capture: true });
            window.addEventListener('blur', reset, { signal });
            slider.addEventListener('blur', reset, { signal });
        });
        slider.addEventListener('input', () => preview(slider.valueAsNumber));
        slider.addEventListener('keydown', event => {
            if (event.key === 'Escape') {
                event.preventDefault();
                event.stopPropagation();
                reset();
                objects.get(shape)?.focus({ preventScroll: true });
            }
        });
        slider.addEventListener('change', commit);
        return slider;
    }

    function layoutFrame(shape) {
        layout(objectFrame, shape);
        const radius = objectFrame.querySelector('[data-handle="radius"]');
        if (radius) {
            // Thumb travel equals the maximum radius, half the shorter side.
            radius.style.width = `calc(${50 * Math.min(shape.width, shape.height) / shape.width}% + 16px)`;
        }
        if (!shape.groupMatrix)
            objectFrame.style.transform = shape.drawing?.rotation ? `rotate(${shape.drawing.rotation}deg)` : '';
        const clearance = {
            n: shape.y, s: deck.height - shape.y - shape.height,
            w: shape.x, e: deck.width - shape.x - shape.width,
        };
        let moveEdge = 'n';
        for (const [edge, distance] of Object.entries(clearance)) {
            objectFrame.style.setProperty('--room-' + edge, slidePoints(distance));
            if (distance > clearance[moveEdge]) moveEdge = edge;
        }
        if (!gesture) {
            objectFrame.dataset.moveEdge = moveEdge;
            objectFrame.dataset.rotateEdge = clearance.n >= 45 || clearance.n >= clearance.s ? 'n' : 's';
        }
    }

    function nearestField(shape, { clientX, clientY }) {
        let nearest, distance = Infinity;
        for (const paragraph of shape.paragraphs) {
            const field = fields.get(paragraph);
            if (!field || field.readOnly) continue;
            if (shape.paragraphs.length === 1) return field;
            const { left, right, top, bottom } = field.getBoundingClientRect();
            const gap = Math.hypot(Math.max(left - clientX, 0, clientX - right),
                Math.max(top - clientY, 0, clientY - bottom));
            if (gap < distance) {
                nearest = field;
                distance = gap;
            }
        }
        return nearest;
    }

    function slidePoint(event) {
        const { left, top, width, height } = canvas.getBoundingClientRect();
        if (!width || !height) return;
        return {
            x: Math.max(0, Math.min(deck.width, (event.clientX - left) * deck.width / width)),
            y: Math.max(0, Math.min(deck.height, (event.clientY - top) * deck.height / height)),
        };
    }

    function drawBounds(type, start, end) {
        // Match CreateObjectShape's default sizes when the pointer only clicks.
        const text = type === 'textBox', line = type.startsWith('line');
        const minimum = line ? 0 : 1;
        const width = Math.min(deck.width, end ? Math.max(minimum, Math.abs(end.x - start.x)) : text ? 240 : 144);
        const height = Math.min(deck.height, end ? Math.max(minimum, Math.abs(end.y - start.y)) : text ? 60 : line ? 36 : 96);
        return {
            x: Math.min(deck.width - width, start.x, end?.x ?? start.x),
            y: Math.min(deck.height - height, start.y, end?.y ?? start.y),
            width, height,
        };
    }

    function startDrawing(command, label) {
        if (drawButton.disabled || !canOpenSlidePanel() || busy()) return;
        cancelDrawing?.();
        const controller = new AbortController();
        const { signal } = controller;
        const hint = byId('draw-hint').firstElementChild;
        const { type, color } = command;
        const preview = svgElement('svg', { class: 'draw-preview', 'data-type': type, 'aria-hidden': 'true' });
        preview.style.fill = color ?? 'none';
        const line = type.startsWith('line');
        const drawing = { geometry: line ? 'line' : type === 'arrow' ? 'rightArrow' : type };
        let down, start;
        cancelDrawing = cancel;
        canvas.focus({ preventScroll: true });
        canvas.classList.add('drawing');
        hint.textContent = label + (line ? ' · Drag to size from top left to bottom right. Esc to cancel.' :
            ' · Click to place or drag to size. Esc to cancel.');
        canvas.addEventListener('pointerdown', event => {
            if (event.button !== 0 || down) return;
            event.preventDefault();
            event.stopPropagation();
            start = slidePoint(event);
            if (!start || busy()) return cancel();
            down = event;
            canvas.setPointerCapture?.(event.pointerId);
            hint.textContent = '';
            canvas.append(preview);
            update(event);
        }, { capture: true, signal });
        for (const kind of ['pointermove', 'pointerup', 'pointercancel', 'lostpointercapture'])
            canvas.addEventListener(kind, update, { signal });
        canvas.addEventListener('blur', cancel, { signal });
        window.addEventListener('blur', cancel, { signal });
        window.addEventListener('pagehide', cancel, { signal });
        document.addEventListener('keydown', event => {
            if (event.key !== 'Escape') return;
            event.preventDefault();
            cancel();
            drawButton.focus({ preventScroll: true });
        }, { capture: true, signal });

        function cancel() {
            cancelDrawing = undefined;
            controller.abort();
            if (down && canvas.hasPointerCapture?.(down.pointerId)) canvas.releasePointerCapture(down.pointerId);
            canvas.classList.remove('drawing');
            preview.remove();
            hint.textContent = '';
        }

        function update(event) {
            if (!down || down.pointerId !== event.pointerId) return;
            if (event.type === 'pointercancel' || event.type === 'lostpointercapture') return cancel();
            const point = slidePoint(event);
            if (!point) return cancel();
            const drag = Math.hypot(event.clientX - down.clientX, event.clientY - down.clientY) >= 3;
            const bounds = drawBounds(type, start, drag ? point : undefined);
            if (event.type === 'pointerup') {
                cancel();
                if (drawButton.disabled || busy() || line && !validLineSize(bounds.width, bounds.height)) return;
                if (type === 'textBox') void insertTextBox(bounds);
                else void runEdit({ ...command, ...bounds });
                return;
            }
            // The server stores unsigned extents. Preview the actual direction even on a reverse drag.
            const width = bounds.width || 1, height = bounds.height || 1;
            layout(preview, { ...bounds, width, height });
            preview.setAttribute('viewBox', `0 0 ${width} ${height}`);
            const geometry = presetGeometry({ drawing, ...bounds }, width, height);
            preview.replaceChildren(geometry);
            if (type === 'lineDoubleArrow') lineMarker(preview, geometry, 'start', 'triangle', 'var(--accent)');
            if (line && type !== 'line') lineMarker(preview, geometry, 'end', 'triangle', 'var(--accent)');
        }
    }

    function startGesture(event, shape, edge = 'move') {
        if (event.button === 0) cellDraft?.field.blur();
        if (event.button !== 0 || !mayAuthor() || composingField || gesture || !canTransform(shape, edge)) return;
        const multiple = edge === 'move' && selectedObjects.length > 1 && selectedObjects.includes(shape);
        if (multiple && savingText) return;
        const { width, height } = canvas.getBoundingClientRect();
        if (!width || !height) return;
        event.preventDefault();
        if (!multiple) selectObject(shape);
        selectParagraph(undefined);
        const handle = event.currentTarget.dataset.handle;
        (handle ? event.currentTarget : objects.get(shape)).focus({ preventScroll: true });
        const shapes = multiple ? selectedObjects : [shape];
        const frame = multiple ? selectionBounds(shapes) : shape;
        gesture = { shape, shapes, frame, edge, pointer: event.pointerId, x: event.clientX, y: event.clientY,
            scaleX: deck.width / width, scaleY: deck.height / height };
        if (multiple && !handle) gesture.clickTarget = event.target.closest('textarea, td') ?? objects.get(shape);
        else if (!handle && event.target.matches('.shape-text, .paragraph')) gesture.textInterior = true;
        if (edge === 'rotate') {
            const rect = objects.get(shape).getBoundingClientRect();
            const cx = rect.left + rect.width / 2, cy = rect.top + rect.height / 2;
            const angle = point => Math.atan2(point.clientY - cy, point.clientX - cx) * 180 / Math.PI;
            const origin = angle(event);
            gesture.angle = point => (shape.drawing.rotation ?? 0) + angle(point) - origin;
        } else if (edge === 'move') {
            gesture.anchors = alignmentAnchors(frame);
            const targets = deck.slides[index].shapes.filter(other => !shapes.includes(other)).map(alignmentAnchors);
            gesture.guides = [
                [0, deck.width / 2, deck.width, ...targets.flatMap(target => target[0])],
                [0, deck.height / 2, deck.height, ...targets.flatMap(target => target[1])],
            ];
        }
        // Keep both clicks targeted at the shape when starting an inline text edit.
        gesture.capture = !handle && !multiple && canAddShapeText(shape) ? objects.get(shape) : canvas;
        gesture.capture.setPointerCapture?.(event.pointerId);
    }

    function transformBounds(shape, edge, dx, dy) {
        if (edge === 'move') return { x: shape.x + dx, y: shape.y + dy };
        const horizontal = edge.includes('w') ? -1 : Number(edge.includes('e'));
        const vertical = edge.includes('n') ? -1 : Number(edge.includes('s'));
        const line = shape.drawing?.geometry === 'line';
        const minWidth = line ? 0 : Math.min(8, shape.width);
        const minHeight = line ? 0 : Math.min(8, shape.height);
        if (shape.groupMatrix) {
            const { a, b, c, d } = shape.groupMatrix;
            const determinant = a * d - b * c;
            const localX = (d * dx - c * dy) / determinant;
            const localY = (a * dy - b * dx) / determinant;
            const width = Math.max(minWidth, shape.width + horizontal * localX);
            const height = Math.max(minHeight, shape.height + vertical * localY);
            if (line && !validLineSize(width, height)) return {};
            const left = horizontal < 0 ? shape.width - width : 0;
            const top = vertical < 0 ? shape.height - height : 0;
            return { width, height, x: shape.x + a * left + c * top, y: shape.y + b * left + d * top };
        }
        const angle = (shape.drawing?.rotation ?? 0) * Math.PI / 180;
        const cos = Math.cos(angle), sin = Math.sin(angle);
        const width = Math.max(minWidth, shape.width + horizontal * (dx * cos + dy * sin));
        const height = Math.max(minHeight, shape.height + vertical * (-dx * sin + dy * cos));
        if (line && !validLineSize(width, height)) return {};
        const centerX = horizontal * (width - shape.width) / 2;
        const centerY = vertical * (height - shape.height) / 2;
        return { width, height, x: shape.x + centerX * cos - centerY * sin + (shape.width - width) / 2,
            y: shape.y + centerX * sin + centerY * cos + (shape.height - height) / 2 };
    }

    function previewBounds(shape, bounds) {
        const box = objects.get(shape);
        const preview = { ...shape, ...bounds };
        layout(box, preview);
        const drawing = box.querySelector('.shape-drawing');
        if (drawing && shape.drawing.geometry === 'line') {
            drawing.setAttribute('viewBox', `0 0 ${preview.width || 1} ${preview.height || 1}`);
            for (const line of drawing.querySelectorAll('line')) {
                line.setAttribute('x2', preview.width);
                line.setAttribute('y2', preview.height);
            }
        }
        if (drawing) {
            drawing.style.width = slidePoints(preview.width || 1);
            drawing.style.height = slidePoints(preview.height || 1);
            if (bounds?.width != null) drawing.setAttribute('preserveAspectRatio', 'none');
            else drawing.removeAttribute('preserveAspectRatio');
        }
    }

    function alignmentAnchors(shape) {
        const { x, y, width, height, groupMatrix } = shape;
        if (groupMatrix) {
            const { a, b, c, d } = groupMatrix;
            const projection = (origin, first, second) => [
                origin + Math.min(0, first) + Math.min(0, second),
                origin + (first + second) / 2,
                origin + Math.max(0, first) + Math.max(0, second),
            ];
            return [projection(x, a * width, c * height), projection(y, b * width, d * height)];
        }
        const angle = (shape.drawing?.rotation ?? 0) * Math.PI / 180;
        const cos = Math.abs(Math.cos(angle)), sin = Math.abs(Math.sin(angle));
        const cx = x + width / 2, cy = y + height / 2;
        const halfWidth = (width * cos + height * sin) / 2, halfHeight = (width * sin + height * cos) / 2;
        return [[cx - halfWidth, cx, cx + halfWidth], [cy - halfHeight, cy, cy + halfHeight]];
    }

    function selectionBounds(shapes) {
        const anchors = shapes.map(alignmentAnchors);
        const x = Math.min(...anchors.map(anchor => anchor[0][0]));
        const y = Math.min(...anchors.map(anchor => anchor[1][0]));
        return { x, y, width: Math.max(...anchors.map(anchor => anchor[0][2])) - x,
            height: Math.max(...anchors.map(anchor => anchor[1][2])) - y };
    }

    function alignDrag(axis, delta, tolerance) {
        let guide;
        let adjustment = tolerance;
        for (const point of gesture.anchors[axis]) {
            for (const target of gesture.guides[axis]) {
                const offset = target - (point + delta);
                if (Math.abs(offset) < Math.abs(adjustment)) {
                    guide = target;
                    adjustment = offset;
                }
            }
        }
        return guide === undefined ? { delta } : { delta: delta + adjustment, guide };
    }

    function showAlignmentGuide(axis, position) {
        let line = canvas.querySelector(`.alignment-guide[data-axis="${axis}"]`);
        if (position === undefined) {
            line?.remove();
            return;
        }
        if (!line) {
            line = document.createElement('span');
            line.className = 'alignment-guide';
            line.dataset.axis = axis;
            line.setAttribute('aria-hidden', 'true');
            canvas.append(line);
        }
        const vertical = axis === 'x';
        line.style[vertical ? 'left' : 'top'] = 100 * position / (vertical ? deck.width : deck.height) + '%';
    }

    function normalizeRotation(degrees, step = 1) {
        return (Math.round(degrees / step) * step % 360 + 360) % 360;
    }

    function turnObject(shape, delta) {
        if (selectedShape === shape && !gesture && canTransform(shape, 'rotate')) {
            const rotation = normalizeRotation((shape.drawing.rotation ?? 0) + delta);
            void runEdit({ kind: 'rotate', shape: shape.id, rotation });
        }
    }

    function moveGesture(event) {
        if (event.pointerId !== gesture?.pointer) return;
        const dx = event.clientX - gesture.x, dy = event.clientY - gesture.y;
        if (!gesture.last && Math.hypot(dx, dy) < 3) return;
        gesture.last = { clientX: event.clientX, clientY: event.clientY, pointerId: event.pointerId };
        canvas.classList.add('transforming');
        if (gesture.angle) {
            const { shape } = gesture;
            const rotation = gesture.rotation = normalizeRotation(gesture.angle(event), event.shiftKey ? 15 : 1);
            const drawing = { ...shape.drawing, rotation };
            previewBounds(shape, { drawing });
            layoutFrame({ ...shape, drawing });
            objectFrame.dataset.rotation = rotation + '°';
            objectFrame.style.setProperty('--counter-rotation', -rotation + 'deg');
            return;
        }
        let horizontal = { delta: dx * gesture.scaleX }, vertical = { delta: dy * gesture.scaleY };
        if (gesture.anchors && !event.altKey) {
            horizontal = alignDrag(0, horizontal.delta, 6 * gesture.scaleX);
            vertical = alignDrag(1, vertical.delta, 6 * gesture.scaleY);
        }
        showAlignmentGuide('x', horizontal.guide);
        showAlignmentGuide('y', vertical.guide);
        const { shapes, frame, edge } = gesture;
        const dxPoints = horizontal.delta, dyPoints = vertical.delta;
        gesture.bounds = shapes.map(shape => transformBounds(shape, edge, dxPoints, dyPoints));
        shapes.forEach((shape, i) => previewBounds(shape, gesture.bounds[i]));
        layoutFrame({ ...frame, ...transformBounds(frame, edge, dxPoints, dyPoints) });
    }

    function cancelGesture(restore = true) {
        if (!gesture) return;
        const { shapes, frame, pointer, capture } = gesture;
        gesture = undefined;
        if (capture.hasPointerCapture?.(pointer)) capture.releasePointerCapture(pointer);
        canvas.classList.remove('transforming');
        if (objectFrame) delete objectFrame.dataset.rotation;
        showAlignmentGuide('x');
        showAlignmentGuide('y');
        if (restore) {
            shapes.forEach(shape => previewBounds(shape));
            layoutFrame(frame);
        }
    }

    function finishGesture(event) {
        if (event.pointerId !== gesture?.pointer) return;
        if (event.type === 'pointerup') moveGesture(event);
        const { shape, shapes, bounds, clickTarget, textInterior, edge, rotation } = gesture;
        if (event.type === 'pointerup' && edge === 'rotate') {
            if (rotation == null) {
                cancelGesture();
                turnObject(shape, 90);
            } else if (rotation !== shape.drawing.rotation) {
                void runEdit({ kind: 'rotate', shape: shape.id, rotation }, undefined, shapes);
            }
        } else if (event.type === 'pointerup' && bounds) {
            const edit = shapes.length > 1 ? moveObjectsEdit(shapes, bounds) : transformEdit(shape, bounds[0], .00008);
            if (edit) void runEdit(edit, undefined, shapes);
        }
        cancelGesture();
        if (event.type === 'pointerup' && !bounds)
            (textInterior ? nearestField(shape, event) : clickTarget)?.click();
    }

    function transformObject(shape, bounds) {
        const edit = transformEdit(shape, bounds, .00008);
        if (edit) void runEdit(edit);
    }

    function transformEdit(shape, bounds, minimumDelta = 0) {
        const changes = Object.entries(bounds).filter(([key, value]) => value !== shape[key] &&
            Math.abs(shape[key] - value) >= minimumDelta);
        return changes.length ? { kind: 'transform', shape: shape.id,
            ...tableLayoutTarget(shape), ...Object.fromEntries(changes) } : null;
    }

    function moveObjects(shapes, positions) {
        if (!mayAuthor() || savingText || gesture || !shapes.every(shape => objects.has(shape) && canSelectTogether(shape))) return;
        const edit = moveObjectsEdit(shapes, positions);
        if (edit) void runEdit(edit);
    }

    function moveObjectsEdit(shapes, positions) {
        if (positions.some(({ x, y }, i) => Math.abs(x - shapes[i].x) >= .00008 || Math.abs(y - shapes[i].y) >= .00008))
            return { kind: 'moveObjects', positions: positions.map(({ x, y }, i) => ({ shape: shapes[i].id, x, y })) };
    }

    function alignSelectedObjects(direction) {
        const horizontal = ['left', 'center', 'right'].indexOf(direction);
        const vertical = ['top', 'middle', 'bottom'].indexOf(direction);
        if (selectedObjects.length < 2 || horizontal < 0 && vertical < 0) return;
        const axis = Number(vertical >= 0);
        const edge = axis ? vertical : horizontal;
        const target = alignmentAnchors(selectionBounds(selectedObjects))[axis][edge];
        moveObjects(selectedObjects, selectedObjects.map(shape => {
            const delta = target - alignmentAnchors(shape)[axis][edge];
            return { x: shape.x + (axis ? 0 : delta), y: shape.y + (axis ? delta : 0) };
        }));
    }

    function cellAt(row, column) {
        const table = selectedShape?.table;
        if (!table || !table.rows[row] || column < 0 || column >= table.columns.length) return;
        for (let r = row; r >= 0; r--) {
            const cell = table.rows[r].cells.find(cell => r + cell.rowSpan > row &&
                cell.column <= column && cell.column + cell.colSpan > column);
            if (cell) return { ...cell, row: r };
        }
    }

    function selectCell(row, column, extend = false) {
        const cell = cellAt(row, column);
        if (!cell) return;
        activeCell = cell;
        if (!extend || !cellAnchor) cellAnchor = cell;
        updateTableControls();
        updateFormatControls(true);
    }

    function rangeForCells() {
        if (!activeCell || !cellAnchor) return;
        const row = Math.min(activeCell.row, cellAnchor.row);
        const column = Math.min(activeCell.column, cellAnchor.column);
        const endRow = Math.max(activeCell.row + activeCell.rowSpan, cellAnchor.row + cellAnchor.rowSpan);
        const endColumn = Math.max(activeCell.column + activeCell.colSpan, cellAnchor.column + cellAnchor.colSpan);
        return { row, column, rows: endRow - row, columns: endColumn - column };
    }

    function cellFormatReason() {
        const table = selectedShape.table;
        if (!mayAuthor() || !table.canEdit) return 'Cell formatting is unavailable.';
        const { row, column, rows, columns } = rangeForCells();
        // The server skips covered cells inside a range, but the starting coordinate must be visible.
        if (!table.rows[row].cells.some(cell => cell.column === column))
            return 'Start the selection at the first cell of the merged region.';
        for (let r = row; r < row + rows; r++) {
            if (table.rows[r].cells.some(cell => cell.column >= column && cell.column < column + columns && cell.formatReadOnly))
                return 'The selection contains a cell with read-only formatting.';
        }
        return '';
    }

    function tableSizeValue(input) {
        const { table } = selectedShape;
        return input === tableHeight ? table.rows[activeCell.row].height : table.columns[activeCell.column];
    }

    function updateTableSizes(editable) {
        const draft = tableSizeDraft;
        if (draft && (!editable || draft.slide !== deck.slides[index] || draft.shape !== selectedShape ||
            draft.row !== activeCell.row || draft.column !== activeCell.column)) tableSizeDraft = undefined;
        if (editable) {
            for (const input of [tableHeight, tableWidth]) {
                if (tableSizeDraft?.input !== input) input.value = tableSizeValue(input);
            }
        }
        updateDraftWarning();
    }

    function updateTableControls() {
        const cells = objects.get(selectedShape)?.querySelectorAll('td[data-row]');
        const range = rangeForCells();
        const editable = Boolean(selectedShape?.table?.canEdit && range && !presenting);
        const enabled = editable && mayAuthor();
        const textOnly = editable && !canChangeTableLayout(selectedShape);
        // A structural save briefly clears the selection while restoring the edited table.
        const openDuringSave = authoring && tableToolsButton.getAttribute('aria-expanded') === 'true';
        tableToolsButton.disabled = !(enabled || openDuringSave);
        tableToolsButton.title = editable ? textOnly ? 'Table tools (edit and format cell text)' : 'Table tools' :
            'Select an editable table cell for Table tools.';
        tableEditCell.disabled = !enabled;
        separateTableButton.hidden = !editable || !selectedShape.table.canSeparateObjects;
        separateTableButton.disabled = !enabled || separateTableButton.hidden;
        const layoutEnabled = enabled && !textOnly;
        for (const input of tableInputs) input.disabled = !layoutEnabled;
        updateTableSizes(editable && !textOnly);
        if (editable) {
            const { row, column, rows, columns } = range;
            byId('table-text-only').hidden = !textOnly;
            for (const control of tableLayoutTools) control.hidden = textOnly;
            const multiple = activeCell.row !== cellAnchor.row || activeCell.column !== cellAnchor.column;
            byId('table-position').textContent = multiple
                ? `Rows ${row + 1} to ${row + rows}, columns ${column + 1} to ${column + columns}`
                : `Row ${row + 1}, column ${column + 1}`;
            for (const td of cells) {
                const r = Number(td.dataset.row), c = Number(td.dataset.column);
                const included = r < row + rows && r + td.rowSpan > row && c < column + columns && c + td.colSpan > column;
                td.toggleAttribute('data-cell-selected', included);
            }
            if (!textOnly) {
                const { fill, border } = activeCell;
                byId('table-fill').value = colorHex.test(fill) ? fill : '#ffffff';
                byId('table-border').value = colorHex.test(border) ? border : '#cbd5e1';
            }
        }
        const reasons = layoutEnabled ? tableCommandReasons() : {};
        for (const button of tableCommands) {
            const reason = reasons[button.dataset.tableCommand];
            button.disabled = !layoutEnabled || Boolean(reason);
            button.title = reason || '';
        }
    }

    function validTableCellStyle(cell) {
        const validPaint = value => value == null || typeof value === 'string' && tablePaintHex.test(value);
        const validBold = value => value == null || typeof value === 'boolean';
        if (![cell.fill, cell.border, cell.textColor].every(validPaint) || !validBold(cell.bold) ||
            !validFormat(cell.format, tablePaintHex) || cell.formatReadOnly != null && typeof cell.formatReadOnly !== 'boolean' ||
            cell.borderColors != null && (!Array.isArray(cell.borderColors) || cell.borderColors.length !== 4 ||
                !cell.borderColors.every(validPaint))) return false;
        if (cell.paragraphs != null) {
            if (!Array.isArray(cell.paragraphs)) return false;
            let start = 0;
            for (const paragraph of cell.paragraphs) {
                if (paragraph?.start !== start || !Number.isInteger(paragraph.length) || paragraph.length < 0 ||
                    !supportedAlignments.includes(paragraph.align)) return false;
                const end = start + paragraph.length;
                if (end !== cell.text.length && cell.text[end] !== '\n') return false;
                start = end + 1;
            }
            if (start !== cell.text.length + 1) return false;
        }
        if (cell.textRuns == null) return true;
        let end = 0;
        return Array.isArray(cell.textRuns) && cell.textRuns.every(run => {
            if (!Number.isInteger(run?.start) || run.start < end || !Number.isInteger(run.length) ||
                run.length < 1 || run.start + run.length > cell.text.length || !validPaint(run.color) ||
                !validBold(run.bold) || !validFormat(run.format, tablePaintHex)) return false;
            end = run.start + run.length;
            return true;
        });
    }

    function validTable(table) {
        return table == null || typeof table.canEdit === 'boolean' &&
            (table.textOnly == null || typeof table.textOnly === 'boolean') &&
            (table.canSeparateObjects == null || typeof table.canSeparateObjects === 'boolean') &&
            Array.isArray(table.columns) && table.columns.length > 0 &&
            table.columns.every(width => Number.isFinite(width) && width > 0) &&
            Array.isArray(table.rows) && table.rows.length > 0 &&
            table.rows.every((row, i) => Number.isFinite(row?.height) && row.height > 0 &&
                Array.isArray(row.cells) && row.cells.every(cell =>
                    Number.isInteger(cell?.column) && cell.column >= 0 &&
                    Number.isInteger(cell.colSpan) && cell.colSpan > 0 && cell.column + cell.colSpan <= table.columns.length &&
                    Number.isInteger(cell.rowSpan) && cell.rowSpan > 0 && i + cell.rowSpan <= table.rows.length &&
                    typeof cell.text === 'string' && validTableCellStyle(cell)));
    }

    function validShape(shape) {
        return Number.isInteger(shape?.id) &&
            [shape.x, shape.y, shape.width, shape.height, shape.fontSize].every(Number.isFinite) &&
            (shape.groupMatrix == null ? shape.groupPath == null && shape.groupTransform == null :
                [shape.groupMatrix.a, shape.groupMatrix.b, shape.groupMatrix.c, shape.groupMatrix.d].every(Number.isFinite) &&
                (shape.groupTransform == null || typeof shape.groupTransform.canMove === 'boolean' &&
                    typeof shape.groupTransform.canResize === 'boolean') &&
                Array.isArray(shape.groupPath) && shape.groupPath.length > 0 &&
                shape.groupPath.every(id => Number.isInteger(id) && id > 0 && id <= 0xffffffff)) &&
            validTable(shape.table) && Array.isArray(shape.paragraphs) && shape.paragraphs.every(paragraph =>
                typeof paragraph?.text === 'string' && typeof paragraph.readOnly === 'boolean' &&
                (paragraph.mixed == null || typeof paragraph.mixed === 'boolean') &&
                (paragraph.formatFingerprint == null || typeof paragraph.formatFingerprint === 'string') &&
                (paragraph.mixedProperties == null || Array.isArray(paragraph.mixedProperties) &&
                    paragraph.mixedProperties.every(key => characterFormatKeys.includes(key))) &&
                validFormat(paragraph.format));
    }

    function validFormat(format, paint = colorHex) {
        return format == null || typeof format === 'object' && !Array.isArray(format) &&
            (format.bold == null || typeof format.bold === 'boolean') &&
            (format.italic == null || typeof format.italic === 'boolean') &&
            (format.underline == null || typeof format.underline === 'boolean') &&
            (format.strike == null || typeof format.strike === 'boolean') &&
            (format.list == null || ['bullet', 'number', 'none'].includes(format.list)) &&
            (format.fontFamily == null || typeof format.fontFamily === 'string') &&
            (format.fontSize == null || Number.isFinite(format.fontSize) && format.fontSize > 0) &&
            (format.characterSpacing == null || Number.isFinite(format.characterSpacing)) &&
            (format.color == null || typeof format.color === 'string' && paint.test(format.color)) &&
            (format.align == null || supportedAlignments.includes(format.align));
    }

    async function request(options, previousImages) {
        const response = await fetch(document.body.dataset.apiUrl, {
            cache: 'no-store', credentials: 'same-origin', headers: { Accept: 'application/json' }, ...options,
            redirect: options?.method === 'POST' ? 'manual' : 'follow',
        });
        const data = await response.json().catch(() => null);
        if (response.ok && data?.imagesReused === true) {
            if (!previousImages || data.imageDigest !== previousImages.digest || !data.deck || data.deck.images != null) {
                throw new Error('The server returned invalid presentation pictures.');
            }
            data.deck.images = previousImages.urls;
        }
        if (!response.ok || typeof data?.name !== 'string' || !Array.isArray(data.deck?.slides)
            || !Number.isFinite(data.deck.width) || data.deck.width <= 0
            || !Number.isFinite(data.deck.height) || data.deck.height <= 0
            || !data.deck.slides.every(slide => Array.isArray(slide?.shapes) && slide.shapes.every(validShape) &&
                (slide.sectionName == null || typeof slide.sectionName === 'string') &&
                (slide.notes == null || Number.isInteger(slide.slideId) && slide.slideId > 0 &&
                    typeof slide.notes.text === 'string' && slide.notes.text.length <= notesText.maxLength &&
                    (slide.notes.readOnly == null || typeof slide.notes.readOnly === 'boolean')))
            || (data.presenceScope != null && typeof data.presenceScope !== 'string')
            || (data.canWrite !== undefined && typeof data.canWrite !== 'boolean')
            || typeof data.csrfToken !== 'string' || typeof data.version !== 'string' || typeof data.canEdit !== 'boolean') {
            throw Object.assign(new Error(data?.error || 'The server did not return a presentation.'), { status: response.status });
        }
        return data;
    }

    function trimRestoreHistory() {
        for (const stack of [history, future]) {
            const last = stack.findLastIndex(action => action.restore);
            if (last >= 0) stack.splice(0, last + 1);
        }
    }

    function useRevision(data) {
        peerRefreshPending = false;
        const token = typeof data.history === 'string' && data.history ? data.history : undefined;
        if (data.historyReset || historyToken && !token) trimRestoreHistory();
        historyToken = token;
        version = data.version;
        csrfToken = data.csrfToken;
        revisionImages = typeof data.imageDigest === 'string' && /^[A-Fa-f0-9]{64}$/.test(data.imageDigest) &&
            Array.isArray(data.deck.images) && data.deck.images.length
            ? { digest: data.imageDigest, urls: data.deck.images } : undefined;
        mergeScope = data.mergeScope;
        presenceScope = data.presenceScope;
        canWrite = data.canWrite;
        canEdit = data.canEdit && data.canWrite !== false && !data.deck.readOnly;
        if (deck !== data.deck) {
            deck.slideManagementReadOnly = data.deck.slideManagementReadOnly;
            data.deck.slides.forEach(({ sectionName, notes, canRenameSection }, i) => {
                const slide = deck.slides[i];
                slide.notes = notes;
                if (slide.sectionName === sectionName && slide.canRenameSection === canRenameSection) return;
                if (authoring?.edit?.kind === 'renameSection' && authoring.edit.slide === i)
                    authoring.interveningRevision = true;
                slide.sectionName = sectionName;
                slide.canRenameSection = canRenameSection;
                updateThumbnailSection(thumbnailButton(i), slide);
            });
        }
        byId('document-name').textContent = byId('document-name').title = data.name;
        document.title = data.name + ' · CellBridge';
    }

    function showError(message, retry) {
        byId('message').textContent = message;
        byId('retry').hidden = !retry;
        byId('notice').hidden = false;
    }

    function busy(includeTextSave = true) {
        if (includeTextSave && savingText || savingNotes || authoring || gesture || thumbnailDrag || choosingImage ||
            sectionDraft || cellDraft || pictureDraft || authoringDraft?.dialog.open || chartDialog.open || paintTools.open ||
            failure?.conflict || session.recoveryMessage || composingField || notesCompositionSlide != null) return true;
        if (sizeDraft() || textLayoutDraft() || tableSizeDraft || tableDrag || cornerDrag) return true;
        if (!notesPane.hidden && !notesText.hidden && notesText.value !==
            (notesDrafts.get(notesFieldSlide)?.text ?? notesFieldBaseline ?? '').replace(/\r\n?/g, '\n')) return true;
        for (const [paragraph, field] of fields) {
            // Textareas normalize carriage returns to line feeds.
            if (field.value !== paragraph.text.replace(/\r\n?/g, '\n')) return true;
        }
        return false;
    }

    function refreshedIndex(previousSlide, previousIndex, slides) {
        const slideId = previousSlide?.slideId;
        return slideId == null ? previousIndex : slides.findIndex(slide => slide.slideId === slideId);
    }

    function refreshedShape(previousSlide, nextSlide, shape) {
        if (!nextSlide) return;
        if (nextSlide.shapes.includes(shape)) return shape;
        if (shape.id > 0) return nextSlide.shapes.find(next => next.id === shape.id && sameGroupPath(shape, next));
        if (shape.role == null || previousSlide.slideId == null || nextSlide.slideId !== previousSlide.slideId) return;

        const matches = nextSlide.shapes.filter(next => next.role === shape.role);
        if (matches.length === 1) return matches[0];
    }

    function patchObjectEdit(data, edit) {
        const inserted = insertion.includes(edit?.kind);
        const moved = edit?.kind === 'moveObjects';
        const transformed = edit?.kind === 'transform';
        if ((!inserted && !moved && !transformed) || edit.slide !== index || presenting || !canEdit ||
            !data.canEdit || data.deck.readOnly || deck.width !== data.deck.width || deck.height !== data.deck.height ||
            deck.slides.length !== data.deck.slides.length) return false;

        const slide = deck.slides[index];
        const nextSlide = data.deck.slides[index];
        const affected = new Set(moved ? edit.positions.map(position => position.shape) : [edit.shape]);
        let addedAt = -1;
        if (inserted) {
            const ids = new Set(slide.shapes.map(shape => shape.id));
            addedAt = nextSlide.shapes.findIndex(shape => shape.id > 0 && !ids.has(shape.id));
            if (addedAt < 0) return false;
        }

        // Check the whole snapshot before changing the DOM. An unexpected server
        // change uses the full install, including permissions and object content.
        const updates = [];
        const imageUpdates = [];
        for (const [i, previous] of deck.slides.entries()) {
            const next = data.deck.slides[i];
            const added = i === index ? addedAt : -1;
            if (previous.slideId !== next.slideId || previous.background !== next.background ||
                JSON.stringify(previous.backgroundGradient) !== JSON.stringify(next.backgroundGradient) ||
                next.shapes.length !== previous.shapes.length + Number(added >= 0)) return false;
            for (const [number, shape] of previous.shapes.entries()) {
                const nextNumber = number + Number(added >= 0 && number >= added);
                const saved = next.shapes[nextNumber];
                // The server can insert before the virtual body placeholder. Its
                // paragraph label doesn't depend on its index in the slide.
                if (nextNumber !== number && (shape.id !== -2 || shape.paragraphs.length !== 1)) return false;
                const bounds = i === index && affected.has(shape.id) ? transformState(shape) : undefined;
                const image = shape.drawing?.image;
                const savedImage = saved.drawing?.image;
                const comparable = { ...saved, ...bounds };
                const remapped = image != null && savedImage != null && image !== savedImage;
                if (remapped) comparable.drawing = { ...saved.drawing, image };
                if (JSON.stringify(shape) !== JSON.stringify(comparable) ||
                    deck.images?.[image] !== data.deck.images?.[savedImage]) return false;
                if (bounds && boundsKeys.some(key => saved[key] !== bounds[key])) {
                    if (!objects.has(shape)) return false;
                    updates.push({ number, shape, saved });
                }
                if (remapped) imageUpdates.push([shape, saved.drawing]);
            }
        }

        const previous = deck;
        deck = data.deck;
        // Reuse the objects captured by canvas event listeners and text history.
        for (const [i, button] of [...rail.children].entries()) {
            const oldSlide = previous.slides[i];
            const newSlide = deck.slides[i];
            const thumbnail = thumbnails.get(button);
            thumbnail.slide = newSlide;
            if (oldSlide.sectionName !== newSlide.sectionName || oldSlide.canRenameSection !== newSlide.canRenameSection)
                updateThumbnailSection(button, newSlide);
            for (const [number, shape] of oldSlide.shapes.entries()) {
                const added = i === index && addedAt >= 0 && number >= addedAt;
                newSlide.shapes[number + Number(added)] = shape;
            }
        }
        const thumbnail = thumbnails.get(rail.children[index]);
        for (const { number, shape, saved } of updates) {
            // Keep the previous bounds available to recordAuthoring for Undo.
            slide.shapes[number] = { ...shape };
            const resized = shape.width !== saved.width || shape.height !== saved.height;
            Object.assign(shape, transformState(saved));
            for (const box of [objects.get(shape), thumbnail.preview.children[number]]) {
                if (!box) continue;
                layout(box, shape);
                if (resized && shape.chart) box.querySelector('.chart-graphic')?.replaceWith(chartGraphic(shape));
                else if (resized) box.querySelector('.shape-drawing')?.replaceWith(renderDrawing(shape, box === objects.get(shape)));
            }
        }
        for (const [shape, drawing] of imageUpdates) shape.drawing = drawing;
        // Moving one column of a comparison can change the left/right labels of both columns.
        if (updates.some(({ shape }) => ['Heading', 'Content'].includes(shape.placeholder))) {
            for (const [number, shape] of nextSlide.shapes.entries()) {
                if (!['Heading', 'Content'].includes(shape.placeholder)) continue;
                shape.paragraphs.forEach((paragraph, p) => fields.get(paragraph)?.setAttribute('aria-label',
                    paragraphLabel(nextSlide, shape, number, p, shape.placeholder)));
            }
        }

        useRevision(data);
        if (inserted) {
            const shape = nextSlide.shapes[addedAt];
            canvas.insertBefore(renderShape(nextSlide, shape, addedAt, false, new Set()), canvas.children[addedAt] ?? null);
            if (thumbnail.rendered) {
                thumbnail.preview.insertBefore(renderShape(nextSlide, shape, addedAt, true),
                    thumbnail.preview.children[addedAt] ?? null);
            }
            if (objects.has(shape)) selectObject(shape);
        } else if (moved) {
            const shapes = movableObjects(nextSlide, edit.positions.map(position => position.shape));
            if (shapes?.every(shape => objects.has(shape))) selectObjects(shapes);
        } else if (authoring?.replay) {
            const shape = nextSlide.shapes.find(shape => shape.id === edit.shape);
            if (objects.has(shape)) selectObject(shape);
        }
        if (objectFrame) layoutFrame(selectedShape ?? selectionBounds(selectedObjects));
        updateUnsupported(nextSlide);
        return true;
    }

    function patchSlideThumbnails(data, edit) {
        const moving = edit?.kind === 'slideMove';
        if (!moving && edit?.kind !== 'slideInsert' && edit?.kind !== 'slideDuplicate') return false;
        if (presenting || !canEdit || !data.canEdit || canWrite !== data.canWrite || presenceScope !== data.presenceScope ||
            data.version === version || textDirty()) return false;

        const { slides, images, ...settings } = deck;
        const { slides: nextSlides, images: nextImages, ...nextSettings } = data.deck;
        if (JSON.stringify(settings) !== JSON.stringify(nextSettings) ||
            nextSlides.length !== slides.length + Number(!moving) || !slideOrder(slides) || !slideOrder(nextSlides)) return false;
        if (images !== nextImages) {
            if ((images != null && !Array.isArray(images)) || (nextImages != null && !Array.isArray(nextImages))) return false;
            const sources = (images ?? []).slice().sort();
            const nextSources = (nextImages ?? []).slice().sort();
            if (sources.length !== nextSources.length || sources.some((source, i) => source !== nextSources[i])) return false;
        }

        const source = edit.slide;
        const target = moving ? edit.target : source + 1;
        if (!slides[source] || !nextSlides[target]) return false;
        const buttons = [...rail.children];
        const moved = moving ? buttons.splice(source, 1)[0] : undefined;
        buttons.splice(target, 0, moved);
        const imageUpdates = [];
        for (const [i, nextSlide] of nextSlides.entries()) {
            if (!moving && i === target) continue;
            const previous = thumbnails.get(buttons[i])?.slide;
            if (!previous) return false;
            const { shapes, sectionName, ...content } = previous;
            const { shapes: nextShapes, sectionName: nextSection, ...nextContent } = nextSlide;
            if (JSON.stringify(content) !== JSON.stringify(nextContent) || shapes.length !== nextShapes.length) return false;
            for (const [number, shape] of shapes.entries()) {
                const saved = nextShapes[number];
                const image = shape.drawing?.image;
                const nextImage = saved.drawing?.image;
                // Slide order can change the indexes assigned to identical pictures.
                const remapped = image != null && nextImage != null && image !== nextImage;
                const comparable = remapped ? { ...saved, drawing: { ...saved.drawing, image } } : saved;
                if (images?.[image] !== nextImages?.[nextImage] || JSON.stringify(shape) !== JSON.stringify(comparable)) return false;
                if (remapped) imageUpdates.push([shape, saved.drawing]);
            }
        }

        // Keep the shapes and paragraphs captured by preview and canvas events.
        deck = data.deck;
        clearThumbnailDrag();
        if (moving) rail.insertBefore(moved, rail.children[target + Number(source < target)] ?? null);
        else addThumbnail(nextSlides[target], target);
        for (const [number, button] of buttons.entries()) {
            if (!button) continue;
            const thumbnail = thumbnails.get(button);
            const slide = nextSlides[number];
            slide.shapes = thumbnail.slide.shapes;
            if (thumbnail.slide.sectionName !== slide.sectionName || thumbnail.slide.canRenameSection !== slide.canRenameSection)
                updateThumbnailSection(button, slide);
            if (thumbnail.number !== number) thumbnail.numberText.nodeValue = `${number + 1} `;
            thumbnail.number = number;
            thumbnail.slide = slide;
        }
        for (const [shape, drawing] of imageUpdates) shape.drawing = drawing;
        return true;
    }

    function install(data, edit, copiedShape) {
        data.deck.slides.forEach(prepareParagraphs);
        if (patchObjectEdit(data, edit)) {
            changed.clear();
            failure = null;
            autosaved = false;
            refreshFind();
            updateControls();
            byId('notice').hidden = true;
            return;
        }
        const previousIndex = index;
        const previousSlides = deck?.slides;
        const previousSlide = previousSlides?.[previousIndex];
        const active = document.activeElement;
        const previousObject = selectedShape;
        const previousObjects = selectedObjects;
        const focusedObject = previousObjects.find(shape => objects.get(shape) === active);
        const previousCell = activeCell;
        const previousAnchor = cellAnchor;
        const handle = objectFrame?.contains(active) ? active.dataset.handle : undefined;
        const objectFocused = objects.get(previousObject) === active || Boolean(active.closest('td[data-row]'));
        const thumbnail = [...rail.children].indexOf(active);
        const previousField = fields.get(activeParagraph);
        const shape = previousField && previousSlide?.shapes.find(shape => shape.paragraphs.includes(activeParagraph));
        const scroll = [rail, stage].map(element => [element, element.scrollLeft, element.scrollTop]);
        const paragraphIndex = shape?.paragraphs.indexOf(activeParagraph);
        const selection = shape && textSelection(previousField);
        const fieldScroll = shape && { scrollLeft: previousField.scrollLeft, scrollTop: previousField.scrollTop };
        const box = shape && previousField.closest('.shape-text');
        const boxScroll = box && { scrollLeft: box.scrollLeft, scrollTop: box.scrollTop };

        const keepThumbnails = patchSlideThumbnails(data, edit);
        if (!keepThumbnails) deck = data.deck;
        useRevision(data);
        changed.clear();
        if (!edit) history.length = future.length = 0;
        failure = null;
        autosaved = false;
        document.body.style.setProperty('--ratio', deck.width / deck.height);
        if (!keepThumbnails) {
            clearThumbnails();
            deck.slides.forEach(addThumbnail);
        }
        const nextIndex = refreshedIndex(previousSlide, previousIndex, deck.slides);
        const insertedSlide = edit?.kind === 'slideInsert' || edit?.kind === 'slideDuplicate';
        const restoreSlide = edit?.kind === 'restore' && edit.target != null;
        const target = restoreSlide ? edit.target : insertedSlide ? Math.min(edit.slide + 1, deck.slides.length - 1) :
            edit?.kind === 'slideMove' ? edit.target : ['transform', 'moveObjects'].includes(edit?.kind) ? edit.slide :
                nextIndex < 0 ? previousIndex : nextIndex;
        const keepCanvas = keepThumbnails && edit.kind === 'slideMove' && target === nextIndex;
        selectSlide(target, false, { keepCanvas, keepThumbnails });
        findButton.disabled = false;
        refreshFind();
        updateControls();
        byId('notice').hidden = true;

        if (!keepCanvas && shape && !insertedSlide) {
            const nextShape = refreshedShape(previousSlide, deck.slides[nextIndex], shape);
            const paragraph = nextShape?.paragraphs[paragraphIndex];
            const field = fields.get(paragraph);
            const focusedTool = formatTools.contains(active);
            if (field) {
                selectParagraph(paragraph);
                if (active === previousField) field.focus({ preventScroll: true });
                else if (focusedTool) active.focus({ preventScroll: true });
                field.setSelectionRange(...selection);
                Object.assign(field, fieldScroll);
                Object.assign(field.closest('.shape-text'), boxScroll);
            } else if (!canvas.hidden && (active === previousField || focusedTool)) canvas.focus({ preventScroll: true });
        }
        const newSlide = deck.slides[index];
        const restoreObjects = !copiedShape && !keepCanvas && newSlide && previousSlide && !insertedSlide &&
            edit?.kind !== 'slideDelete' && index === nextIndex;
        if (restoreObjects) {
            const added = (insertion.includes(edit?.kind) || edit?.addedObject) &&
                newSlide.shapes.find(shape => !previousSlide.shapes.some(previous => previous.id === shape.id));
            const object = added || previousObject && refreshedShape(previousSlide, newSlide, previousObject);
            if (objects.has(object)) {
                selectObject(object);
                if (previousCell && object.table?.canEdit && !added) {
                    const row = edit?.kind === 'tableMerge' ? edit.row : previousCell.row;
                    const column = edit?.kind === 'tableMerge' ? edit.column : previousCell.column;
                    const preserveRange = edit?.kind === 'tableTextFormat' || authoring?.replay?.action.edit === 'tableTextFormat';
                    if (preserveRange) cellAnchor = cellAt(previousAnchor.row, previousAnchor.column);
                    selectCell(Math.min(row, object.table.rows.length - 1), Math.min(column, object.table.columns.length - 1),
                        preserveRange);
                }
                if (handle) {
                    // The save keeps controls disabled until the request finishes.
                    if (authoring) authoring.focusHandle = handle;
                    else objectFrame.querySelector(`[data-handle="${handle}"]`)?.focus({ preventScroll: true });
                } else if (objectFocused) {
                    const cell = activeCell && objects.get(object).querySelector(`[data-row="${activeCell.row}"][data-column="${activeCell.column}"]`);
                    (cell || objects.get(object)).focus({ preventScroll: true });
                }
            } else if (objectFocused || handle) canvas.focus({ preventScroll: true });
        }
        if (authoring?.replay && edit?.kind === 'transform') {
            const object = newSlide?.shapes.find(shape => shape.id === edit.shape);
            if (objects.has(object)) selectObject(object);
        }
        if (edit?.kind === 'moveObjects' || restoreObjects && previousObjects.length > 1) {
            const ids = edit?.positions?.map(position => position.shape) ?? previousObjects.map(shape => shape.id);
            const restored = movableObjects(newSlide, ids);
            if (restored?.every(shape => objects.has(shape))) {
                selectObjects(restored);
                if (handle === 'move') {
                    if (authoring) authoring.focusHandle = handle;
                    else objectFrame.querySelector('[data-handle="move"]').focus({ preventScroll: true });
                } else if (focusedObject) {
                    const focused = restored.find(shape => shape.id === focusedObject.id) ?? restored[0];
                    objects.get(focused).focus({ preventScroll: true });
                }
            } else if (focusedObject || handle) canvas.focus({ preventScroll: true });
        }
        if (thumbnail >= 0) {
            const nextThumbnail = insertedSlide || restoreSlide ? index : refreshedIndex(previousSlides?.[thumbnail], thumbnail, deck.slides);
            (rail.children[nextThumbnail] ?? rail.children[index])?.focus({ preventScroll: true });
        }
        if (objects.has(copiedShape)) {
            selectObject(copiedShape);
            if (active === document.body || active === objectActions || active === duplicateObjectButton || active === slideActions ||
                thumbnail >= 0 || objectFocused || handle || active === canvas)
                objects.get(copiedShape).focus({ preventScroll: true });
        }
        for (const [element, left, top] of scroll) {
            element.scrollLeft = left;
            element.scrollTop = top;
        }
        if (!previousSlide || index !== previousIndex || insertedSlide || edit?.kind === 'slideMove' ||
            edit?.kind === 'slideDelete' || previousSlide.slideId !== deck.slides[index]?.slideId) revealThumbnail();
    }

    // Only the local gestures up to the next restore belong to this version of the deck.
    // Older entries may refer to a slide or shape that is currently deleted.
    function bindTextHistory(stack) {
        for (let i = stack.length - 1; i >= 0 && !stack[i].restore; i--) {
            const action = stack[i];
            const slide = deck.slides[action.slide];
            const shape = refreshedShape(action.slideId == null ? slide : action, slide, action.shape);
            const paragraph = shape?.paragraphs[action.paragraphIndex];
            if (!paragraph || paragraph.readOnly || action.slideId != null && slide.slideId !== action.slideId) {
                stack.splice(0, i + 1);
                break;
            }
            action.paragraph = paragraph;
        }
    }

    async function load() {
        byId('notice').hidden = true;
        setStatus('loading', 'Loading…');
        try {
            install(await request());
            if (presenceScope) session.collaborate({
                snapshot: () => ({ version, presenceScope, csrfToken, canWrite, canEdit }),
                busy,
                load: signal => request({ signal }),
                install,
                onPeerChange: pending => {
                    if (peerRefreshPending === pending) return;
                    peerRefreshPending = pending;
                    updateControls();
                },
            });
        } catch (error) {
            deck = null;
            canEdit = false;
            clearThumbnails();
            updateNotesPane();
            setStatus('error', 'Open failed');
            showError(error.message, true);
        }
    }

    function pendingChanges() {
        const changes = [];
        let initial;
        deck.slides.forEach(({ shapes }, slide) => {
            for (const shape of shapes) {
                shape.paragraphs.forEach((p, paragraph) => {
                    if (!changed.has(p)) return;
                    const change = { slide, shape: shape.id, paragraph, text: p.text };
                    if (p.initial && shape.canAddText === true) {
                        initial ??= { ...change, initial: p };
                        return;
                    }
                    const keys = formatKeys.filter(key => formatChanged(p, key));
                    if (keys.length) change.format = Object.fromEntries(keys.map(key => [key, p.format[key]]));
                    changes.push(change);
                });
            }
        });
        // Save ordinary edits before a structural edit takes its Undo snapshot.
        return changes.length || !initial ? changes : [initial];
    }

    function recoveryPosition(shape) {
        return ['x', 'y', 'width', 'height'].map(key =>
            key + ' ' + Number(shape[key].toFixed(3)) + ' pt').join(', ');
    }

    function recoverySlideParagraph(heading, shape, text, format, mixed) {
        const { bold, italic, underline, fontFamily, align, color, fontSize } = format;
        const appearance = [bold ? 'bold' : 'regular weight', italic ? 'italic' : 'upright',
            align + ' aligned', fontSize + ' pt', 'text color ' + color];
        if (fontFamily) appearance.push(fontFamily);
        if (format.characterSpacing) appearance.push('character spacing ' + format.characterSpacing + ' pt');
        if (underline) appearance.push('underline');
        if (format.strike) appearance.push('strikethrough');
        if (format.list !== 'none') appearance.push(format.list === 'number' ? 'numbered list' : 'bulleted list');
        if (mixed) appearance.push('some run formatting varies');
        return [heading, recoveryPosition(shape), text || '(empty)', 'Format: ' + appearance.join(', ')].join('\n');
    }

    function recoveryReport() {
        const local = [];
        const original = [];
        const latest = [];
        let useLatest = Boolean(recoverySlides);
        const attempted = new Set(uncertainChanges?.map(({ slide, shape, paragraph }) => slide + '/' + shape + '/' + paragraph));
        for (const [slideIndex, slide] of (deck?.slides ?? []).entries()) {
            const heading = 'Slide ' + (slideIndex + 1);
            const remote = recoverySlides?.[slideIndex];
            for (const [index, shape] of slide.shapes.entries()) {
                for (const [p, paragraph] of shape.paragraphs.entries()) {
                    const text = fields.get(paragraph)?.value ?? paragraph.text;
                    if (!changed.has(paragraph) && text === paragraph.text.replace(/\r\n?/g, '\n') &&
                        !attempted.has(slideIndex + '/' + shape.id + '/' + p)) continue;
                    const label = heading + ' · Object ' + (index + 1) + ' · Paragraph ' + (p + 1);
                    local.push(recoverySlideParagraph(label, shape, text, paragraph.format,
                        paragraph.mixed && paragraph.mixedProperties?.some(key => !paragraph.forceFormat.has(key))));
                    original.push(recoverySlideParagraph(label, shape, paragraph.saved, paragraph.savedFormat, paragraph.mixed));
                    const other = remote?.shapes[index];
                    if (useLatest && slide.slideId === remote?.slideId && sameShape(shape, other) && other.paragraphs[p]) {
                        const value = other.paragraphs[p];
                        latest.push(recoverySlideParagraph(label, other, value.text, effectiveFormat(other, value.format), value.mixed));
                    } else useLatest = false;
                }
            }
        }
        for (const [slideId, { text, before, number }] of notesDrafts) {
            const label = `Slide ${number} · Speaker notes`;
            local.push(label + '\n' + text);
            original.push(label + '\n' + before);
            const remote = recoverySlides?.find(slide => slide.slideId === slideId);
            if (remote?.notes) latest.push(label + '\n' + remote.notes.text);
            else useLatest = false;
        }
        if (recoveryAuthoring) {
            local.push(recoveryAuthoring.local);
            original.push(recoveryAuthoring.original);
            latest.push('Original state for the command\n' + recoveryAuthoring.original);
        }
        if (sectionDraft && sectionDraft.field.value !== sectionDraft.initial) {
            const { number, field, initial } = sectionDraft;
            const heading = `Slide ${number + 1} · Section name\n`;
            local.push(heading + field.value);
            original.push(heading + initial);
            useLatest = false;
        }
        if (cellDraftDirty() && cellDraft.field.value !== cellDraft.submitted) {
            const { command, field, slide } = cellDraft;
            const cell = recoveryCommand({ ...command, text: field.value }, slide);
            local.push(cell.local);
            original.push(cell.original);
            useLatest = false;
        }
        if (pictureDraftDirty() && !pictureDraft.saving) {
            const draft = recoveryCommand({ ...pictureCommand(pictureDraft), slide: pictureDraft.number }, pictureDraft.slide);
            if (draft.local !== recoveryAuthoring?.local) {
                local.push(draft.local);
                original.push(draft.original);
                latest.push('Original picture\n' + draft.original);
            }
        }
        const draft = recoveryDialogDraft();
        if (draft) {
            local.push('Current dialog draft\n' + draft.local);
            original.push(draft.original);
            latest.push('Original state for the dialog draft\n' + draft.original);
        }
        return { local: local.join('\n\n'), comparison: (useLatest ? latest : original).join('\n\n'), latest: useLatest };
    }

    function recoveryDialogDraft() {
        if (chartDraft?.address.edit === 'chartSeries') {
            const { series, shape } = chartDraft.address;
            const changes = seriesChanges();
            if (Object.keys(changes).length && JSON.stringify(changes) !== chartDraft.submitted)
                return recoveryCommand({ kind: 'chartSeries', slide: chartView.number, shape,
                    chartSeries: { series, ...changes } }, chartView.slide);
        } else if (chartDraftDirty() && chartField.value !== chartDraft.submitted) {
            const { address: { edit, series, point, shape }, expected, percent } = chartDraft;
            if (edit === 'chartLabel') return recoveryCommand({ kind: edit, slide: chartView.number, shape,
                chartLabel: { series, point, expected, text: chartField.value } }, chartView.slide);
            const parsed = parseChartPoint(chartField.value, percent);
            const value = parsed?.significantDigits <= 15 ? parsed.value : chartField.value;
            return recoveryCommand({ kind: 'chartPoint', slide: chartView.number, shape,
                chartPoint: { series, point, expected, value } }, chartView.slide);
        }
        if (authoringDraft?.dialog.open && changedDialogFields(authoringDraft.submitted ?? authoringDraft.initial)) {
            const { dialog, getEdit, slide, number, initial } = authoringDraft;
            const edit = getEdit();
            if (edit && typeof edit !== 'string') return recoveryCommand({ ...edit, slide: number }, slide);
            const labels = initial.map(([field, value]) => [field.labels[0].textContent.trim(), field.value, value]);
            return {
                local: [dialog.querySelector('h2').textContent, ...labels.map(([label, value]) => label + ': ' + value)].join('\n'),
                original: labels.map(([label, , value]) => label + ': ' + value).join('\n'),
            };
        }
    }

    function recoveryCommand(edit, slide) {
        const index = slide?.shapes.findIndex(shape => shape.id === edit.shape) ?? -1;
        const shape = slide?.shapes[index];
        const heading = 'Slide ' + (edit.slide + 1) + (shape ? ' · Object ' + (index + 1) : '');
        const command = edit.kind.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase();
        const details = [heading, command[0].toUpperCase() + command.slice(1)];
        const original = [slide ? heading : heading + ' · No original slide'];
        if (edit.kind === 'renameSection') return {
            local: [...details, edit.text].join('\n'), original: [...original, 'Section name', slide.sectionName ?? ''].join('\n'),
        };
        if (edit.kind === 'chartSeries') {
            const { series, slideId, ...changes } = edit.chartSeries;
            const identity = [shape.chart.title || 'Chart data', 'Series ' + (series + 1) + ' · ' + shape.chart.series[series].name];
            const initial = seriesStyle(shape, series);
            const values = style => Object.keys(changes).map(key => key + ': ' + style[key]);
            return { local: [...details, ...identity, ...values(changes)].join('\n'),
                original: [...original, ...identity, ...values(initial)].join('\n') };
        }
        if (edit.kind === 'chartPoint' || edit.kind === 'chartLabel') {
            const { series, point, expected, value, text } = edit[edit.kind];
            const seriesIndex = shape?.chartSeriesIds?.indexOf(series);
            const identity = [
                shape?.chart?.title || 'Chart data',
                'Series ' + (shape?.chart?.series[seriesIndex]?.name ?? series) + ' (ID ' + series + ')',
                point == null ? 'Series name' : 'Category ' + (shape?.chart?.labels[point] ?? point + 1) + ' (point ' + (point + 1) + ')',
            ].join('\n');
            if (edit.kind === 'chartLabel') return { local: [...details, identity, 'Proposed label: ' + text].join('\n'),
                original: [...original, identity, 'Original label: ' + expected].join('\n') };
            const proposed = typeof value === 'number' ? 'Proposed raw value: ' : 'Proposed input text: ';
            return { local: [...details, identity, proposed + value].join('\n'),
                original: [...original, identity, 'Original raw value: ' + expected].join('\n') };
        }
        if (edit.kind === 'pictureCrop') {
            for (const [edge, fraction] of Object.entries(edit.crop)) {
                details.push(edge + ': ' + fraction);
                original.push(edge + ': ' + (shape?.drawing?.crop?.[edge] ?? 0));
            }
        } else if (edit.kind === 'pictureAlt') {
            details.push('Alt text: ' + (edit.text || '(empty)'));
            original.push('Alt text: ' + (shape?.drawing?.altText || '(empty)'));
        } else if (edit.kind === 'replaceImage') {
            details.push('This summary omits the replacement picture. Keep the original file to replace it again.');
        } else if (edit.kind === 'textBox') {
            for (const [key, value] of Object.entries(edit.textBox)) {
                details.push(key + ': ' + value);
                original.push(key + ': ' + textBoxValue(shape.textBox, key));
            }
        } else if (edit.kind === 'shapeGradient') {
            details.push(JSON.stringify(edit.gradient));
            original.push(JSON.stringify(shape.drawing.gradient ?? shape.drawing.fill ?? 'none'));
        } else if (edit.kind === 'lineStyle') {
            const initial = lineStyleValues(shape.drawing);
            for (const [key, value] of Object.entries(edit.lineStyle)) {
                details.push(key + ': ' + value);
                original.push(key + ': ' + (initial[key] || 'custom'));
            }
        } else if (edit.kind === 'moveObjects') {
            for (const { shape: id, x, y } of edit.positions) {
                const index = slide?.shapes.findIndex(shape => shape.id === id) ?? -1;
                const object = slide?.shapes[index];
                const label = index < 0 ? `Object ID ${id}` : `Object ${index + 1} (ID ${id})`;
                details.push(label, positionText(x, y));
                original.push(label, object ? positionText(object.x, object.y) : 'Original position unavailable');
            }
        } else if (edit.kind === 'transform' && shape) details.push(recoveryPosition({ ...shape, ...edit }));
        else {
            if (edit.kind === 'insertImage') details.push('This summary omits the image. Keep the original file to insert it again.');
            if (edit.target != null) details.push('Destination: slide ' + (edit.target + 1));
            for (const key of ['row', 'column']) {
                if (edit[key] != null) details.push(key + ' ' + (edit[key] + 1));
            }
            for (const key of ['rows', 'columns', 'type', 'color', 'width', 'height', 'rotation', 'cornerRadius', 'text']) {
                if (edit[key] != null) details.push(key + ': ' + edit[key]);
            }
        }
        if (shape) original.push(recoveryPosition(shape));
        if (edit.kind === 'setHyperlink' || edit.kind === 'removeHyperlink') original.push('Link: ' + (shape?.link ?? 'none'));
        const row = shape?.table?.rows[edit.row];
        const cell = row?.cells.find(cell => cell.column === edit.column);
        if (edit.kind === 'tableText' && cell) original.push('Text: ' + cell.text);
        else if (edit.kind === 'tableTextFormat' && cell) {
            const format = cellTextFormat(shape, cell);
            original.push('First cell: ' + cell.text);
            for (const [key, value] of Object.entries(edit.tableFormat)) {
                details.push(key + ': ' + value);
                original.push(key + ': ' + format[key]);
            }
        }
        else if (edit.kind === 'tableFill' && cell) original.push('Fill: ' + (cell.fill ?? 'none'));
        else if (edit.kind === 'tableBorder' && cell) original.push('Border: ' + (cell.border ?? 'none'));
        else if (edit.kind === 'tableRowHeight' && row) original.push('Height: ' + row.height + ' pt');
        else if (edit.kind === 'tableColumnWidth' && shape?.table) original.push('Width: ' + shape.table.columns[edit.column] + ' pt');
        return { local: details.join('\n'), original: original.join('\n') };

        function positionText(x, y) {
            return `x ${Number(x.toFixed(5))} pt, y ${Number(y.toFixed(5))} pt`;
        }
    }

    function sameGroupPath(local, remote) {
        return JSON.stringify(local.groupPath ?? null) === JSON.stringify(remote.groupPath ?? null);
    }

    function sameShape(local, remote) {
        return remote && local.id === remote.id && local.x === remote.x && local.y === remote.y &&
            local.link === remote.link && local.canEditLink === remote.canEditLink &&
            local.canAddText === remote.canAddText && local.canEditTextBox === remote.canEditTextBox &&
            local.width === remote.width && local.height === remote.height && local.role === remote.role &&
            JSON.stringify(local.drawing) === JSON.stringify(remote.drawing) &&
            JSON.stringify(local.groupMatrix) === JSON.stringify(remote.groupMatrix) &&
            sameGroupPath(local, remote) &&
            JSON.stringify(local.textBox) === JSON.stringify(remote.textBox) &&
            JSON.stringify(local.chart) === JSON.stringify(remote.chart) &&
            JSON.stringify(local.chartLabelEdits ?? null) === JSON.stringify(remote.chartLabelEdits ?? null) &&
            JSON.stringify(local.chartSeriesEdits ?? null) === JSON.stringify(remote.chartSeriesEdits ?? null) &&
            JSON.stringify(local.chartSeriesIds ?? null) === JSON.stringify(remote.chartSeriesIds ?? null) &&
            JSON.stringify(local.table) === JSON.stringify(remote.table) &&
            local.paragraphs.length === remote.paragraphs.length &&
            local.paragraphs.every((p, i) => p.readOnly === remote.paragraphs[i].readOnly);
    }

    function mergeRemote(fresh, sent) {
        // Materializing a placeholder changes package structure.
        if (sent.some(change => change.shape <= 0) || fresh.slides.length !== deck.slides.length ||
            deck.width !== fresh.width || deck.height !== fresh.height) return false;
        const images = deck.images ?? [], remoteImages = fresh.images ?? [];
        if (images.length !== remoteImages.length || images.some((image, i) => image !== remoteImages[i])) return false;

        const address = (slide, shape, paragraph) => `${slide}/${shape}/${paragraph}`;
        const sentTargets = new Set(sent.map(change => address(change.slide, change.shape, change.paragraph)));
        const updates = new Map();
        for (const [slide, local] of deck.slides.entries()) {
            const remote = fresh.slides[slide];
            if (local.slideId !== remote.slideId || local.sectionName !== remote.sectionName ||
                local.canRenameSection !== remote.canRenameSection ||
                local.hasUnsupportedContent !== remote.hasUnsupportedContent || local.background !== remote.background ||
                JSON.stringify(local.backgroundGradient) !== JSON.stringify(remote.backgroundGradient) ||
                local.shapes.length !== remote.shapes.length ||
                new Set(local.shapes.map(shape => shape.id)).size !== local.shapes.length) return false;
            for (const [shapeIndex, shape] of local.shapes.entries()) {
                const next = remote.shapes[shapeIndex];
                if (!sameShape(shape, next)) return false;

                // Paragraphs have no stable IDs. Equal text can mask a move to a different index.
                const savedTextCounts = new Map();
                for (const { saved } of shape.paragraphs) {
                    savedTextCounts.set(saved, (savedTextCounts.get(saved) ?? 0) + 1);
                }
                let hasLocalTarget = false;
                let hasPossibleMove = false;
                for (const [p, paragraph] of shape.paragraphs.entries()) {
                    // This includes edits made while the first POST or the GET was in flight.
                    const field = fields.get(paragraph);
                    const localTarget = changed.has(paragraph) || sentTargets.has(address(slide, shape.id, p)) ||
                        (field && (field === composingField || field.value !== paragraph.text));
                    if (localTarget) {
                        if (shape.id <= 0 || savedTextCounts.get(paragraph.saved) > 1) return false;
                        hasLocalTarget = true;
                    }
                    const remoteParagraph = next.paragraphs[p];
                    const { text, mixed, formatFingerprint, typeface } = remoteParagraph;
                    const nextFormat = effectiveFormat(next, remoteParagraph.format);
                    if (text === paragraph.saved && Boolean(mixed) === Boolean(paragraph.mixed) &&
                        (formatFingerprint ?? null) === (paragraph.formatFingerprint ?? null) && typeface === paragraph.typeface &&
                        formatKeys.every(key => nextFormat[key] === paragraph.savedFormat[key])) continue;
                    if (localTarget) return false;
                    if (text !== paragraph.saved && savedTextCounts.has(text)) hasPossibleMove = true;
                    updates.set(paragraph, { ...remoteParagraph, format: nextFormat });
                }
                if (hasLocalTarget && hasPossibleMove) return false;
            }
        }

        // Drop history that could overwrite remote edits.
        for (const stack of [history, future]) {
            for (let i = stack.length - 1; i >= 0; i--) {
                if (updates.has(stack[i].paragraph)) stack.splice(i, 1);
            }
        }
        typing = null;
        for (const [paragraph, { text, format, mixed, mixedProperties, formatFingerprint, typeface }] of updates) {
            const textChanged = text !== paragraph.text;
            paragraph.saved = text;
            paragraph.savedFormat = format;
            paragraph.format = { ...format };
            paragraph.mixed = mixed;
            paragraph.mixedProperties = mixedProperties;
            paragraph.formatFingerprint = formatFingerprint;
            paragraph.typeface = typeface;
            setText(paragraph, text);
            updateParagraphStyle(paragraph);
            const field = fields.get(paragraph);
            if (field && textChanged) field.value = text;
        }
        if (updates.size) refreshFind();
        updateFormatControls();
        if (presenting && updates.size) render(canvas, deck.slides[index], false);
        return true;
    }

    // The POST response is a fresh read of the saved package. Keep local paragraph
    // objects and focused fields alive so history, selection and later edits survive.
    function rebase(saved, changes) {
        const mismatch = () => Object.assign(new Error('The saved slide layout changed.'), { status: 409 });
        if (saved.slides.length !== deck.slides.length || saved.slides.some(({ slideId }, i) => {
            const existing = deck.slides[i]?.slideId;
            return existing != null && existing !== slideId;
        })) throw mismatch();
        const updates = new Map();
        for (const change of changes) {
            const local = deck.slides[change.slide].shapes;
            const number = local.findIndex(s => s.id === change.shape);
            const shape = local[number];
            if (!updates.has(shape)) {
                const shapes = saved.slides[change.slide].shapes;
                let result;
                if (change.shape < 0) {
                    // Materialized placeholders receive real shape IDs.
                    const created = shapes.filter(s => s.id > 0 && !local.some(old => old.id === s.id));
                    created.sort((a, b) => a.y - b.y);
                    result = created.find(s => s.role === change.shape) ??
                        (change.shape === -1 ? created[0] : created.at(-1));
                } else {
                    const matches = shapes.filter(s => s.id === change.shape);
                    if (matches.length === 1 && sameGroupPath(shape, matches[0])) result = matches[0];
                }
                if (!result || result.paragraphs.length !== shape.paragraphs.length) throw mismatch();
                updates.set(shape, { number, result, slide: change.slide, sent: new Map() });
            }
            const { result, sent } = updates.get(shape);
            const paragraph = result.paragraphs[change.paragraph];
            if (paragraph?.text !== change.text) throw mismatch();
            if (change.initial && (result.canAddText || paragraph.readOnly)) throw mismatch();
            const format = effectiveFormat(result, paragraph.format);
            if (Object.entries(change.format ?? {}).some(([key, value]) =>
                !(key === 'fontFamily' && value === '') && format[key] !== value)) {
                throw Object.assign(new Error('The saved paragraph formatting changed.'), { status: 409 });
            }
            sent.set(change.paragraph, change);
        }
        const previewShapes = gesture?.shapes ?? authoring?.dragged;
        for (const [shape, { number, result, slide, sent }] of updates) {
            const materialized = shape.id < 0 && result.id > 0;
            const addedText = sent.get(0)?.initial;
            // False capabilities are omitted by the server.
            delete shape.canAddText;
            delete shape.canEditTextBox;
            Object.assign(shape, result, { paragraphs: shape.paragraphs });
            const miniature = thumbnails.get(thumbnailButton(slide))?.preview.children[number];
            if (miniature) layout(miniature, shape);
            if (slide === index && !previewShapes?.includes(shape)) layout(canvas.children[number], shape);
            if (addedText) {
                delete addedText.initial;
                const box = objects.get(shape);
                box?.removeAttribute('title');
                for (const element of [box, miniature]) {
                    const text = element?.querySelector('.shape-text');
                    if (text) layoutTextBox(text, shape);
                }
            }
            if (materialized && slide === index && canEdit && !presenting) {
                attachObject(canvas.children[number], shape, duplicateShapeIds(saved.slides[slide]), number);
                if (objects.has(shape) && shape.paragraphs.includes(activeParagraph)) selectObject(shape);
            }
            shape.paragraphs.forEach((paragraph, p) => {
                const change = sent.get(p);
                const remote = result.paragraphs[p];
                const format = effectiveFormat(shape, remote.format);
                for (const key of formatKeys) {
                    const posted = change?.format?.[key];
                    if (paragraph.format[key] === (posted ?? paragraph.savedFormat[key]) &&
                        (posted !== undefined || !paragraph.forceFormat.has(key))) {
                        paragraph.format[key] = format[key];
                        paragraph.forceFormat.delete(key);
                    }
                }
                paragraph.saved = change?.text ?? paragraph.saved;
                paragraph.savedFormat = format;
                paragraph.mixed = remote.mixed;
                paragraph.mixedProperties = remote.mixedProperties;
                paragraph.formatFingerprint = remote.formatFingerprint;
                paragraph.typeface = remote.typeface;
                for (const key of paragraph.forceFormat) {
                    if (!isMixedProperty(paragraph, key)) paragraph.forceFormat.delete(key);
                }
                trackChange(paragraph);
                updateParagraphStyle(paragraph);
            });
        }
        if (presenting && updates.size) render(canvas, deck.slides[index], false);
        updateFormatControls();
        saved.slides.forEach(({ slideId }, i) => {
            if (slideId != null) deck.slides[i].slideId = slideId;
        });
        // Replacing an out-of-range font size ends the earlier history.
        const barrier = history.findLastIndex(action => action.key === 'fontSize' && !editableSize(action.before) &&
            action.paragraph.savedFormat.fontSize !== action.before);
        if (barrier >= 0) history.splice(0, barrier + 1);
    }

    function postChanges(attempt, changes) {
        const body = JSON.stringify({ version, changes, history: historyToken });
        if (changes.length > 1000 || textEncoder.encode(body).length > 2 * 1024 * 1024) {
            throw new Error('A save can include up to 1,000 changes and 2 MiB. Undo some edits and try again.');
        }
        // The first edit to a character property can replace run values that the editor never received.
        savingMixedFormatBarrier = history.findLast(action => action.force && !action.wasForced &&
            action.paragraph.forceFormat.has(action.key));
        updateControls();
        const headers = { Accept: 'application/json', 'Content-Type': 'application/json', 'X-CellBridge-CSRF': csrfToken };
        const previousImages = revisionImages;
        if (previousImages) headers['X-CellBridge-Image-Digest'] = previousImages.digest;
        return attempt.post(() => request({ method: 'POST', headers, body }, previousImages));
    }

    function slideOrder(slides) {
        const order = slides.map(({ slideId, sectionName }) => ({ slideId, sectionName }));
        if (order.every(slide => Number.isInteger(slide.slideId) && slide.slideId > 0) &&
            new Set(order.map(slide => slide.slideId)).size === order.length) return order;
    }

    function historySlide(slides, id) {
        return slides.filter(slide => slide.slideId === id).length === 1 ?
            slides.findIndex(slide => slide.slideId === id) : -1;
    }

    function historyShape(slides, action) {
        const slide = historySlide(slides, action.slideId);
        if (slide < 0) return {};
        const matches = slides[slide].shapes.filter(shape => shape.id === action.shape);
        return { slide, shape: matches.length === 1 && sameGroupPath(matches[0], action) ? matches[0] : undefined };
    }

    function movableObjects(slide, ids) {
        if (!slide || ids.length < 2 || ids.length > objectSelectionLimit || new Set(ids).size !== ids.length) return;
        const shapes = ids.map(id => {
            const matches = slide.shapes.filter(shape => shape.id === id);
            if (matches.length === 1 && canSelectTogether(matches[0])) return matches[0];
        });
        if (shapes.every(Boolean)) return shapes;
    }

    function objectPositions(slide, ids) {
        return movableObjects(slide, ids)?.map(({ id, x, y }) => ({ shape: id, x, y }));
    }

    function samePositions(positions, expected, tolerance = 1e-8) {
        return positions && positions.length === expected.length && positions.every(({ shape, x, y }, i) =>
            shape === expected[i].shape && Math.abs(x - expected[i].x) < tolerance && Math.abs(y - expected[i].y) < tolerance);
    }

    function sameBounds(shape, bounds) {
        return shape && boundsKeys.every(key => Math.abs(shape[key] - bounds[key]) < 1e-8);
    }

    function historyView(action, redo, slides) {
        const current = redo ? action.before : action.after;
        const target = redo ? action.after : action.before;
        if (action.edit === 'slideMove' && current && target) {
            if (JSON.stringify(slideOrder(slides)) !== JSON.stringify(current)) return;
            return { kind: action.edit, slide: current.findIndex(item => item.slideId === action.slideId),
                target: target.findIndex(item => item.slideId === action.slideId) };
        }
        if (action.edit === 'moveObjects') {
            const slide = historySlide(slides, action.slideId);
            const positions = objectPositions(slides[slide], current.map(position => position.shape));
            if (!samePositions(positions, current)) return;
            return slide === index ? { kind: action.edit, slide, positions: target } : { kind: 'restore' };
        }
        if (action.edit === 'transform' && action.before) {
            const { slide, shape } = historyShape(slides, action);
            if (!sameBounds(shape, current)) return;
            return slide === index ? { kind: action.edit, slide, shape: action.shape } : { kind: 'restore' };
        }
        if (action.edit === 'renameSection' && JSON.stringify(slideOrder(slides)) !== JSON.stringify(current)) return;
        if (chartEdits.includes(action.edit) && !chartMatches(slides, action, current)) return;
        if (redo && (insertion.includes(action.edit) || action.edit === 'copyObject') ||
            !redo && ['deleteObject', 'tableDelete'].includes(action.edit)) {
            return { kind: 'restore', addedObject: true };
        }
        // Keep the user's current slide if they navigated away after inserting or deleting.
        const from = redo ? action.previousIndex : action.nextIndex;
        const to = redo ? action.nextIndex : action.previousIndex;
        return { kind: 'restore', target: index === from ? to : undefined };
    }

    function transformState(shape) {
        return Object.fromEntries(boundsKeys.map(key => [key, shape[key]]));
    }

    function chartMatches(slides, action, expected) {
        const actual = chartValue(slides, action);
        return actual !== undefined && (action.edit === 'chartSeries'
            ? JSON.stringify(actual) === JSON.stringify(expected) : actual === expected);
    }

    function chartAction(edit, previous) {
        const { slideId, series, ...changes } = edit[edit.kind];
        const shape = previous[edit.slide]?.shapes.find(shape => shape.id === edit.shape);
        const address = { edit: edit.kind, slideId, series, shape: edit.shape, groupPath: shape?.groupPath };
        if (edit.kind === 'chartSeries') {
            const initial = seriesStyle(shape, series);
            return { ...address, before: initial, after: { ...initial, ...changes } };
        }
        return { ...address, point: changes.point, before: changes.expected, after: changes.text ?? changes.value };
    }

    function retainHistory() {
        bindTextHistory(history);
        bindTextHistory(future);
    }

    function recordAuthoring(edit, previous, saved, previousIndex) {
        const slide = previous[edit.slide];
        const action = { edit: edit.kind, slideId: slide?.slideId, restore: historyToken };
        if (chartEdits.includes(edit.kind)) {
            Object.assign(action, chartAction(edit, previous));
        } else if (edit.kind === 'transform' && action.slideId > 0) {
            const shape = slide.shapes.find(shape => shape.id === edit.shape);
            Object.assign(action, { shape: edit.shape, groupPath: shape?.groupPath });
            const before = historyShape(previous, action).shape;
            const after = historyShape(saved, action).shape;
            if (before && after) {
                if (sameBounds(after, before)) return retainHistory();
                action.before = transformState(before);
                action.after = transformState(after);
            }
        } else if (edit.kind === 'moveObjects') {
            const ids = edit.positions.map(position => position.shape);
            const before = objectPositions(previous[historySlide(previous, action.slideId)], ids);
            const after = objectPositions(saved[historySlide(saved, action.slideId)], ids);
            if (!Number.isInteger(action.slideId) || action.slideId <= 0 ||
                !before || !samePositions(after, edit.positions, .00008)) {
                throw Object.assign(new Error('The saved result did not match the requested object positions.'), { status: 409 });
            }
            if (samePositions(after, before)) return retainHistory();
            Object.assign(action, { before, after });
        } else if (edit.kind === 'slideMove' || edit.kind === 'renameSection') {
            action.before = slideOrder(previous);
            action.after = slideOrder(saved);
        } else if (['slideInsert', 'slideDuplicate', 'slideDelete'].includes(edit.kind)) {
            Object.assign(action, { previousIndex, nextIndex: index });
        } else if (!slide?.hasUnsupportedContent && ['bringForward', 'sendBackward', 'bringToFront', 'sendToBack'].includes(edit.kind) &&
            JSON.stringify(slide.shapes.map(shape => shape.id)) === JSON.stringify(saved[edit.slide]?.shapes.map(shape => shape.id))) {
            return retainHistory();
        }
        if (historyToken) record(action);
        else historyUnavailable();
    }

    function historyUnavailable(position = history.length) {
        history.splice(0, position);
        future.length = 0;
        showError('The presentation was saved, but Undo is unavailable for this change.', false);
    }

    async function runEdit(command, replay, dragged) {
        if (!mayAuthor() || composingField || notesCompositionSlide != null || sizeDraft() ||
            cellDraft && !cellDraft.saving || command.kind === 'moveObjects' && savingText) return false;
        // Release pointer capture while leaving a dropped object at its preview bounds until saving settles.
        cancelGesture(!dragged);
        const initiator = document.activeElement;
        const job = { edit: { slide: index, ...command }, replay, dragged,
            copyVersion: command.kind === 'copyObject' && command.target != null ? version : undefined,
            focusHandle: objectFrame?.contains(initiator) ? initiator.dataset.handle : undefined };
        const { edit } = job;
        const originalSlide = deck.slides[edit.slide];
        authoring = job;
        typing = null;
        for (const field of fields.values()) field.readOnly = true;
        updateFormatControls();
        updateControls();
        session.changed();
        try {
            await session.flush({ explicit: true });
            if (job.completed) {
                recoveryAuthoring = undefined;
                session.setRecoveryNeeded(false);
            } else if (!job.staleCopy && !replay) {
                recoveryAuthoring = recoveryCommand(edit, originalSlide);
                session.setRecoveryNeeded(true, chartDialog.open ? chartDialog : authoringDraft?.dialog ?? initiator.closest('dialog'));
            }
            if (!job.completed && !job.staleCopy && byId('notice').hidden && !session.recoveryMessage && !session.saveBlock) {
                showError('The command was not saved. Check the connection and save any pending text before trying again.', false);
            }
            return Boolean(job.completed);
        } finally {
            authoring = undefined;
            if (dragged?.every(shape => objects.has(shape))) {
                dragged.forEach(shape => previewBounds(shape));
                if (objectFrame) layoutFrame(selectedShape ?? selectionBounds(selectedObjects));
            }
            for (const field of fields.values()) field.readOnly = selectedObjects.length > 1;
            updateFormatControls();
            updateControls();
            // The new object is visibly selected. Give it keyboard focus too, unless the
            // user has already moved on while saving or a panel still owns focus.
            if (job.completed && !replay && (insertion.includes(command.kind) || command.kind === 'replaceImage') && !authoringDraft &&
                (document.activeElement === document.body || document.activeElement === initiator)) {
                objects.get(selectedShape)?.focus({ preventScroll: true });
            }
            if (document.activeElement === document.body) {
                const handle = job.focusHandle && objectFrame?.querySelector(`[data-handle="${job.focusHandle}"]:enabled`);
                const focus = handle || (initiator.matches(':enabled') ? initiator :
                    !tableTools.hidden && tableTools.contains(initiator) && !tableEditCell.disabled ? tableEditCell : null);
                focus?.focus({ preventScroll: true });
            }
            if (!textDirty()) session.changed();
        }
    }

    async function saveAuthoring(attempt) {
        const job = authoring;
        const replay = job.replay;
        // A structural command is valid only for the version and native IDs it was prepared against.
        // Never rebase or automatically resend it after a conflict.
        byId('notice').hidden = true;
        try {
            if (job.copyVersion != null && job.copyVersion !== version) {
                job.staleCopy = true;
                objectMessage('The presentation changed. Copy the object again.', true);
                return false;
            }
            if (job.interveningRevision || peerRefreshPending) {
                showError('The presentation changed. Review the current slide, then try the command again.', false);
                return false;
            }
            const stack = replay?.redo ? future : history;
            const edit = replay ? historyView(replay.action, replay.redo, deck.slides) : job.edit;
            if (replay && (!historyToken || stack.at(-1) !== replay.action || !edit)) {
                showError('The slide or object changed. This action cannot be undone or redone.', false);
                return false;
            }
            const previousSlides = deck.slides;
            const previousVersion = version;
            const chart = chartEdits.includes(edit.kind) && chartAction(edit, previousSlides);
            const mismatch = message => Object.assign(new Error(message), { status: 409 });
            if (chart && (previousSlides[edit.slide]?.slideId !== chart.slideId ||
                !chartMatches(previousSlides, chart, chart.before))) {
                throw mismatch('The chart data changed before it could be saved.');
            }
            if (edit.kind === 'renameSection' && (previousSlides[edit.slide]?.slideId !== edit.slideId ||
                previousSlides[edit.slide].canRenameSection !== true || deck.slideManagementReadOnly)) {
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
            const previousIndex = index;
            install(data, edit, copiedShape);
            if (replay) {
                if (stack.at(-1) === replay.action) stack.pop();
                bindTextHistory(stack);
                if (historyToken) {
                    const destination = replay.redo ? history : future;
                    destination.push({ ...replay.action, restore: historyToken });
                } else historyUnavailable();
            } else if (data.version !== previousVersion) recordAuthoring(edit, previousSlides, deck.slides, previousIndex);
            else retainHistory();
            job.completed = true;
            return true;
        } catch (error) {
            if (session.isSaveUnavailable(error)) return false;
            if (replay && [410, 422].includes(error.status)) trimRestoreHistory();
            const conflict = [401, 403, 404, 409].includes(error.status);
            failure = { conflict };
            showError(session.recoveryMessage || error.message + (conflict ? ' Copy your edits before reloading.' : ''), false);
            return false;
        } finally {
            job.edit = undefined;
        }
    }

    function postSlideEdit(attempt, edit, restore) {
        const headers = { Accept: 'application/json', 'Content-Type': 'application/json', 'X-CellBridge-CSRF': csrfToken };
        const previousImages = revisionImages;
        if (previousImages) headers['X-CellBridge-Image-Digest'] = previousImages.digest;
        const body = JSON.stringify({ version, history: historyToken, ...(restore ? { restore } : { edit }) });
        return attempt.post(() => request({ method: 'POST', headers, body }, previousImages));
    }

    async function saveNotes(automatic, attempt) {
        if (notesCompositionSlide != null || composingField) return false;
        const [slideId, { text, before }] = notesDrafts.entries().next().value;
        const slide = deck.slides.findIndex(slide => slide.slideId === slideId);
        const mismatch = message => Object.assign(new Error(message), { status: 409 });
        // Canvas edits made during the request belong above the saved notes in Undo.
        const previous = history.at(-1);
        typing = null;
        savingNotes = slideId;
        failure = null;
        byId('notice').hidden = true;
        updateControls();
        try {
            const notes = deck.slides[slide]?.notes;
            if (!notes || notes.readOnly || notes.text !== before)
                throw mismatch('The slide or its speaker notes changed before they could be saved.');
            const order = deck.slides.map(slide => slide.slideId);
            const data = await postSlideEdit(attempt, { kind: 'slideNotes', slide, slideId, text });
            if (data.version === version || data.mergeScope !== mergeScope || data.deck.slides.length !== order.length ||
                data.deck.slides.some((slide, i) => slide.slideId !== order[i]) ||
                data.deck.slides[slide].notes?.text !== text) {
                throw mismatch('The saved speaker notes did not match the requested edit.');
            }
            const draft = notesDrafts.get(slideId);
            if (draft.text === text) notesDrafts.delete(slideId);
            else draft.before = text;
            useRevision(data);
            const position = history.lastIndexOf(previous) + 1;
            if (historyToken) record({ edit: 'slideNotes', slideId, restore: historyToken }, position);
            else historyUnavailable(position);
            if (!canEdit) selectSlide(index);
            autosaved = automatic;
            if (!recoveryAuthoring) session.setRecoveryNeeded(!canEdit && notesDrafts.size !== 0);
            if (dirty()) session.changed();
            return true;
        } catch (error) {
            if (session.isSaveUnavailable(error)) return false;
            const conflict = [401, 403, 404, 409, 410].includes(error.status);
            failure = { conflict };
            const recovery = session.recoveryMessage;
            if (!conflict && !recovery && notesDrafts.get(slideId).text === before) notesDrafts.delete(slideId);
            if (dirty()) session.setRecoveryNeeded(true, chartDialog.open ? chartDialog : authoringDraft?.dialog);
            showError(recovery || error.message + (conflict ? ' Copy your edits before reloading.' : ''), !conflict && !recovery);
            return false;
        } finally {
            savingNotes = undefined;
            updateControls();
        }
    }

    async function save(automatic, attempt) {
        if (!canEdit || failure?.conflict) return false;
        if (!textDirty()) {
            if (notesDrafts.size) return saveNotes(automatic, attempt);
            return authoring?.edit ? saveAuthoring(attempt) : true;
        }
        let changes = pendingChanges();
        savingShapeText = changes[0]?.initial;
        const previous = history.at(-1);
        recoverySlides = undefined;
        savingText = true;
        typing = failure = null;
        byId('notice').hidden = true;
        updateControls();
        try {
            let data;
            try {
                if (savingShapeText) {
                    const { slide, shape, text } = changes[0];
                    data = await postSlideEdit(attempt, { kind: 'shapeText', slide, shape, text });
                } else data = await postChanges(attempt, changes);
            } catch (error) {
                if (error.status !== 409 || notesDrafts.size || savingShapeText) throw error;
                attempt.checkSavePermission();
                if (typeof mergeScope !== 'string' || !mergeScope) throw error;
                const fresh = await request().catch(() => null);
                attempt.checkSavePermission();
                if (!fresh || fresh.mergeScope !== mergeScope || !fresh.canEdit || fresh.deck.readOnly ||
                    notesDrafts.size) throw error;
                if (!mergeRemote(fresh.deck, changes)) {
                    if (fresh.deck.slides.length === deck.slides.length && fresh.deck.width === deck.width && fresh.deck.height === deck.height) {
                        recoverySlides = fresh.deck.slides;
                    }
                    throw error;
                }
                if (authoring) authoring.interveningRevision = true;
                useRevision(fresh);
                changes = pendingChanges();
                updateControls();
                if (changes.length) data = await postChanges(attempt, changes);
            }
            if (data) {
                const barrier = history.lastIndexOf(savingMixedFormatBarrier);
                if (barrier >= 0) history.splice(0, barrier + 1);
                rebase(data.deck, changes);
                useRevision(data);
                if (savingShapeText) {
                    // Collapse the initial typing into a single native creation.
                    // Keep formatting and edits typed during the request above it.
                    let position = history.lastIndexOf(previous) + 1;
                    for (let i = position - 1; i >= 0; i--) {
                        const action = history[i];
                        if (action.paragraph !== savingShapeText) continue;
                        if (action.key) position = i;
                        else {
                            history.splice(i, 1);
                            position--;
                        }
                    }
                    if (historyToken) record({ edit: 'shapeText', restore: historyToken }, position);
                    else historyUnavailable(position);
                }
            }
            if (!canEdit) selectSlide(index);
            autosaved = automatic;
            if (!recoveryAuthoring) session.setRecoveryNeeded(!canEdit && notesDrafts.size !== 0);
            if (dirty()) session.changed();
            return true;
        } catch (error) {
            if (session.isSaveUnavailable(error)) return false;
            if (session.recoveryMessage) uncertainChanges = changes;
            session.setRecoveryNeeded(true, chartDialog.open ? chartDialog : authoringDraft?.dialog);
            const conflict = error.status === 409;
            failure = { conflict };
            const message = session.recoveryMessage || error.message + (conflict ? ' Copy your edits before reloading.' : '');
            showError(message, !conflict && !session.recoveryMessage);
            return false;
        } finally {
            savingText = false;
            savingShapeText = undefined;
            savingMixedFormatBarrier = undefined;
            updateControls();
        }
    }

    function present() {
        if (authoring) return;
        closeFind(false);
        presenting = true;
        document.body.classList.add('presenting');
        selectSlide(index);
        updateControls();
        canvas.focus({ preventScroll: true });
        document.documentElement.requestFullscreen?.()?.catch(() => {});
    }

    function exitPresentation() {
        presenting = false;
        document.body.classList.remove('presenting');
        if (document.fullscreenElement) document.exitFullscreen()?.catch(() => {});
        selectSlide(index);
        updateControls();
        revealThumbnail();
        presentButton.focus({ preventScroll: true });
    }

    function canOpenSlidePanel() {
        if (cellDraft) {
            cellDraft.field.focus({ preventScroll: true });
            return false;
        }
        const panel = document.querySelector('.slide-dialog[open]');
        if (!panel) return true;
        panel.querySelector('input:enabled, select:enabled, textarea:enabled, button:enabled')?.focus({ preventScroll: true });
        return false;
    }

    function selectedCellElement() {
        return activeCell && objects.get(selectedShape)?.querySelector(
            `[data-row="${activeCell.row}"][data-column="${activeCell.column}"]`);
    }

    // Match Workbook's raw address checks. URL parsing alone drops empty userinfo.
    function safeWebAddress(value) {
        if (typeof value !== 'string' || value.length > 4096 ||
            /[\\\s\x00-\x1f\x7f-\x9f<>"\u202a-\u202e\u2066-\u2069]|%(?![\da-f]{2})/i.test(value)) return false;
        const authority = /^https?:\/\/([^/?#]+)/i.exec(value)?.[1];
        if (!authority || authority.includes('@')) return false;
        try {
            const url = new URL(value);
            return Boolean(url.hostname && !url.username && !url.password);
        } catch {
            return false;
        }
    }

    function updateLinkShortcut() {
        const { label, aria } = window.CellBridgeCommands?.linkShortcut ?? {
            label: commandModifier === 'Meta+' ? '⌘+K' : 'Ctrl+K', aria: 'Control+k Meta+k',
        };
        linkButton.title = 'Insert or edit hyperlink (' + label + ')';
        linkButton.setAttribute('aria-keyshortcuts', aria);
    }

    function openLinkEditor(anchor) {
        if (linkButton.disabled || composingField || notesCompositionSlide != null || !canOpenSlidePanel()) return;
        const url = safeWebAddress(selectedShape.link) ? selectedShape.link : '';
        byId('slide-link-heading').textContent = url ? 'Edit hyperlink' : 'Insert hyperlink';
        linkUrl.value = url;
        byId('slide-link-actions').hidden = !url;
        if (url) openLink.href = url;
        else openLink.removeAttribute('href');
        openLinkDialog(anchor, { shape: selectedShape.id, url });
        linkUrl.select();
    }

    function linkEdit({ shape, url }, submitter) {
        if (submitter?.value === 'remove' && url && linkUrl.value === url) return { kind: 'removeHyperlink', shape };
        if (!safeWebAddress(linkUrl.value)) return 'Enter a full HTTP or HTTPS address without credentials, up to 4,096 characters.';
        return linkUrl.value === url ? null : { kind: 'setHyperlink', shape, text: linkUrl.value };
    }

    function adjacentCell(td, backward) {
        // Only merged anchors have a td, in logical row and column order.
        const cells = [...td.closest('table').querySelectorAll('td[data-row]')];
        return cells[cells.indexOf(td) + (backward ? -1 : 1)];
    }

    function focusCell(td) {
        selectCell(Number(td.dataset.row), Number(td.dataset.column));
        td.focus({ preventScroll: true });
    }

    function selectedCellWord(td) {
        const selection = document.getSelection();
        if (!selection?.rangeCount || selection.isCollapsed) return;
        const word = selection.getRangeAt(0);
        const text = td.firstElementChild;
        if (!text.contains(word.commonAncestorContainer)) return;
        // The rendered runs include the same line breaks and UTF-16 offsets as the textarea.
        const prefix = document.createRange();
        prefix.selectNodeContents(text);
        prefix.setEnd(word.startContainer, word.startOffset);
        const start = prefix.toString().length;
        return [start, start + word.toString().length];
    }

    function openCellEditor(replacement, selection) {
        const td = selectedCellElement();
        if (!mayAuthor() || !td || !selectedShape.table?.canEdit || !canOpenSlidePanel()) return;
        if (!tableTools.hidden) tableToolsButton.click();
        const { row, column } = activeCell;
        const field = document.createElement('textarea');
        field.id = 'cell-text';
        field.rows = 1;
        field.maxLength = 32767;
        field.setAttribute('aria-label', `Cell text, row ${row + 1}, column ${column + 1}`);
        field.setAttribute('aria-describedby', 'cell-edit-hint');
        const format = cellTextFormat(selectedShape, activeCell);
        layoutCharacters(field, format);
        layoutAlignment(field, format.align);
        field.value = activeCell.text;
        const draft = cellDraft = {
            td, field, initial: field.value, slide: deck.slides[index], shape: selectedShape,
            command: tableEdit('tableText', { slide: index, row, column }), saving: false,
        };
        td.firstElementChild.hidden = true;
        td.append(field);
        field.addEventListener('input', updateDraftWarning);
        field.addEventListener('focus', () => {
            if (selectedCellElement() !== td && cellDraft === draft) {
                selectObject(draft.shape);
                selectCell(row, column);
            }
        });
        field.addEventListener('compositionstart', () => { draft.composing = true; });
        field.addEventListener('compositionend', () => {
            draft.composing = false;
            if (document.activeElement !== field) queueMicrotask(() => commitCellEditor(draft));
        });
        field.addEventListener('blur', () => {
            if (field.value !== draft.submitted) void commitCellEditor(draft);
        });
        field.addEventListener('keydown', event => {
            // Keep native text selection and undo inside the field.
            if (event.altKey) return;
            event.stopPropagation();
            if (event.isComposing || draft.composing || event.keyCode === 229 || draft.saving) return;
            const shortcut = event.ctrlKey || event.metaKey;
            if (shortcut && event.key.toLowerCase() !== 's') return;
            if (event.key === 'Escape') {
                event.preventDefault();
                closeCellEditor(draft, true);
            } else if (shortcut || event.key === 'Enter' && !event.shiftKey || event.key === 'Tab') {
                const direction = event.key === 'Tab' ? (event.shiftKey ? -1 : 1) : 0;
                if (direction && !adjacentCell(td, direction < 0)) return;
                event.preventDefault();
                if (shortcut && !cellDraftDirty()) void session.flush({ explicit: true });
                else void commitCellEditor(draft, true, direction);
            }
        });
        field.focus({ preventScroll: true });
        if (replacement !== undefined) {
            field.setRangeText(replacement, 0, field.value.length, 'end');
            updateDraftWarning();
        } else if (selection) field.setSelectionRange(...selection);
        else field.setSelectionRange(field.value.length, field.value.length);
    }

    function closeCellEditor(draft, restoreFocus) {
        if (cellDraft !== draft) return;
        cellDraft = undefined;
        draft.field.remove();
        draft.td.firstElementChild.hidden = false;
        updateDraftWarning();
        if (restoreFocus && draft.td.isConnected) {
            selectObject(draft.shape);
            focusCell(draft.td);
        }
    }

    async function commitCellEditor(draft, restoreFocus = false, direction = 0) {
        if (cellDraft !== draft || draft.saving || draft.composing) return;
        const { field, command, slide, shape, td } = draft;
        if (cellDraftDirty()) {
            // Blur can run after a new cell has already been selected. Save to the original anchor.
            if (!mayAuthor() || slide !== deck.slides[command.slide] || !shape.table.canEdit ||
                !objects.get(shape)?.contains(td) || !td.contains(field)) return;
            draft.saving = field.readOnly = true;
            draft.leaving = !restoreFocus;
            draft.submitted = field.value;
            const saved = await runEdit({ ...command, text: field.value });
            if (cellDraft !== draft) return;
            if (!saved && field.isConnected) {
                draft.saving = draft.leaving = false;
                field.readOnly = !mayAuthor();
                return;
            }
        }
        closeCellEditor(draft, restoreFocus);
        const current = selectedCellElement();
        if (!direction || !current || document.activeElement !== current || selectedShape.id !== shape.id ||
            activeCell.row !== command.row || activeCell.column !== command.column) return;
        const next = adjacentCell(current, direction < 0);
        if (next) {
            focusCell(next);
            openCellEditor();
            cellDraft?.field.select();
        }
    }

    function lineStyleValues(drawing) {
        return {
            width: Number(drawing.strokeWidth.toFixed(5)),
            dash: drawing.customDash ? '' : drawing.dash ?? 'solid',
            head: drawing.head ?? 'none', tail: drawing.tail ?? 'none',
        };
    }

    function outlineStyleLabel(shape) {
        return shape.drawing.geometry === 'line' ? 'Line style' : 'Outline style';
    }

    function openLineStyleEditor(shape, anchor = objects.get(shape)) {
        if (!canStyleOutline(shape) || !canOpenSlidePanel()) return;
        const initial = lineStyleValues(shape.drawing);
        byId('line-style-heading').textContent = outlineStyleLabel(shape);
        byId('line-arrowheads').hidden = shape.drawing.geometry !== 'line';
        lineFields.dash.options[0].hidden = initial.dash !== '';
        for (const [name, value] of Object.entries(initial)) lineFields.namedItem(name).value = value;
        previewLineStyle(shape);
        openLineStyleDialog(anchor, { shape, initial });
    }

    function previewLineStyle(shape) {
        const original = shape.drawing;
        const dash = lineFields.dash.value;
        const drawing = {
            geometry: 'line', stroke: original.stroke ?? 'currentColor',
            strokeWidth: Math.max(0, Math.min(8, lineFields.width.valueAsNumber || 0)),
            dash, customDash: dash ? null : original.customDash,
            head: original.geometry === 'line' ? lineFields.head.value : 'none',
            tail: original.geometry === 'line' ? lineFields.tail.value : 'none',
        };
        byId('line-color-hint').textContent = original.stroke ? 'Use Shape outline to change the line color.' :
            'This line has no color. Choose a color in Shape outline to make it visible.';
        const preview = renderDrawing({ drawing, width: 240, height: 0 });
        byId('line-style-sample').replaceChildren(...preview.children);
    }

    function lineStyleEdit({ shape, initial }) {
        const width = lineFields.width.valueAsNumber;
        if (!Number.isFinite(width) || width < 0 || width > 1584) return 'Enter a width from 0 to 1,584 points.';
        const lineStyle = {};
        if (width !== initial.width) lineStyle.width = width;
        for (const key of shape.drawing.geometry === 'line' ? ['dash', 'head', 'tail'] : ['dash']) {
            const value = lineFields.namedItem(key).value;
            if (value && value !== initial[key]) lineStyle[key] = value;
        }
        return Object.keys(lineStyle).length ? { kind: 'lineStyle', shape: shape.id, lineStyle } : null;
    }

    function openObjectBoundsEditor(shape) {
        if (!canOpenSlidePanel()) return;
        const movable = canTransform(shape, 'move'), resizable = canTransform(shape, 'e');
        const fields = objectBoundsDialog.querySelector('form').elements;
        const initial = {};
        for (const key of boundsKeys) {
            const field = fields.namedItem(key);
            const available = key === 'x' || key === 'y' ? movable : resizable;
            field.disabled = field.labels[0].hidden = !available;
            // Five decimal places distinguish single EMUs. Never submit rounded, untouched fields.
            field.value = available ? Number(shape[key].toFixed(5)) : '';
            if (available) initial[key] = field.valueAsNumber;
        }
        byId('grouped-size-hint').hidden = !shape.groupPath || !resizable;
        openObjectBoundsDialog(objects.get(shape), { shape, initial });
    }

    function objectBoundsEdit({ shape, initial }) {
        const values = [...objectBoundsDialog.querySelectorAll('input:enabled')].map(field => [field.name, field.valueAsNumber]);
        if (values.some(([, value]) => !Number.isFinite(value))) return 'Enter a number in every field.';
        if (!objects.has(shape)) return 'The object changed. Reopen Size and position to continue.';
        const bounds = Object.fromEntries(values.filter(([key, value]) => value !== initial[key]));
        const edit = transformEdit(shape, bounds);
        if (!edit) return null;
        const { x, y, width, height } = { ...shape, ...bounds };
        if (shape.drawing?.geometry === 'line') {
            if (!validLineSize(width, height))
                return 'Enter nonnegative dimensions with at least one positive line dimension.';
        } else if ([bounds.width, bounds.height].some(value => value * emuPerPoint <= .5))
            return 'Enter a positive width and height large enough to save in PowerPoint.';
        // Validate the package coordinate range and the projected slide bounds.
        const { a, b, c, d } = shape.groupMatrix ?? { a: 1, b: 0, c: 0, d: 1 };
        const limit = Math.max(deck.width, deck.height) * 64;
        const localCoordinates = shape.groupPath ? [width, height] : [x, y, width, height];
        if (localCoordinates.some(value => value * emuPerPoint < -2147483648 || value * emuPerPoint > 2147483647) ||
            Math.abs(x) + Math.abs(a * width) + Math.abs(c * height) > limit ||
            Math.abs(y) + Math.abs(b * width) + Math.abs(d * height) > limit)
            return 'Use a smaller position or size within the slide editor’s limits.';
        return edit;
    }

    function updateAuthoringDialog() {
        const { dialog, inputs, buttons, saving } = authoringDraft;
        const locked = !mayAuthor() || Boolean(saving);
        for (const input of inputs) {
            if (input.matches('select, input[type="color"]')) {
                input.disabled = locked || input.id === 'shape-fill' && byId('shape-type').value === 'textBox';
            } else input.readOnly = locked;
        }
        for (const button of buttons) button.disabled = Boolean(saving || button.value !== 'cancel' && locked);
        dialog.querySelector('[data-table-picker] [role="grid"]')?.toggleAttribute('inert', locked);
    }

    function bindAuthoringDialog(dialog, getEdit) {
        const form = dialog.querySelector('form');
        const inputs = [...form.querySelectorAll('input, select, textarea')];
        const buttons = form.querySelectorAll('.dialog-actions button');
        const values = () => inputs.filter(input => !input.closest('[hidden]')).map(input => [input, input.value]);
        form.querySelector('button[value="cancel"]').addEventListener('click', () => {
            if (!authoringDraft?.saving && !authoring) dialog.close();
        });
        const message = document.createElement('p');
        message.className = 'dialog-error';
        message.setAttribute('role', 'status');
        form.querySelector('.dialog-actions').before(message);
        for (const type of ['input', 'change']) form.addEventListener(type, updateDraftWarning);
        form.addEventListener('submit', async event => {
            event.preventDefault();
            const draft = authoringDraft;
            if (draft?.dialog !== dialog || !dialog.open || draft.saving || !mayAuthor() || event.isComposing || !form.reportValidity()) return;
            if (draft.slide !== deck.slides[index] || draft.number !== index ||
                draft.shape && draft.shape !== selectedShape) {
                message.textContent = 'The selection changed. Return to the original slide and object or cancel this edit.';
                return;
            }
            const edit = draft.getEdit(event.submitter);
            if (edit === null) {
                dialog.close();
                return;
            }
            if (typeof edit === 'string') {
                message.textContent = edit;
                return;
            }
            draft.saving = true;
            draft.submitted = values();
            updateAuthoringDialog();
            message.textContent = 'Saving…';
            try {
                const saved = await runEdit(edit);
                if (authoringDraft !== draft) return;
                if (saved) {
                    draft.saved = true;
                    if (insertion.includes(edit.kind)) draft.anchor = objects.get(selectedShape) ?? draft.anchor;
                    if (dialog === linkDialog && draft.anchor instanceof HTMLTextAreaElement)
                        draft.anchor = fields.get(activeParagraph) ?? draft.anchor;
                    dialog.close();
                } else message.textContent = byId('notice').hidden ? 'The command was not saved.' : byId('message').textContent;
            } finally {
                if (authoringDraft === draft) {
                    draft.saving = false;
                    updateAuthoringDialog();
                }
            }
        });
        dialog.addEventListener('cancel', event => {
            if (authoring || authoringDraft?.saving) event.preventDefault();
        });
        dialog.addEventListener('close', () => {
            if (authoringDraft?.dialog !== dialog || dialog.open) return;
            if (!authoringDraft.saved) {
                for (const [field, value] of authoringDraft.initial) field.value = value;
            }
            const { anchor } = authoringDraft;
            authoringDraft = undefined;
            updateDraftWarning();
            if (!window.CellBridgePanel.redirected(dialog) &&
                (document.activeElement === document.body || dialog.contains(document.activeElement))) {
                const target = anchor.isConnected ? anchor : selectedCellElement() ?? objects.get(selectedShape) ?? canvas;
                target.focus({ preventScroll: true });
            }
        });
        return (anchor, command) => {
            if (!mayAuthor() || !anchor || !canOpenSlidePanel()) return;
            authoringDraft = { dialog, anchor, inputs, buttons, initial: values(), getEdit: submitter => getEdit(command, submitter),
                slide: deck.slides[index], number: index, shape: command && selectedShape };
            message.textContent = '';
            updateAuthoringDialog();
            const draft = authoringDraft;
            window.CellBridgePanel.open(dialog, anchor, {
                side: canvas.contains(anchor) ? 'right' : 'bottom',
                keepOpen: () => draft.saving || changedDialogFields(draft.initial),
            });
            inputs.find(input => !input.disabled)?.focus({ preventScroll: true });
        };
    }

    function tableLayoutTarget(shape) {
        return shape.table?.textOnly && canChangeTableLayout(shape) ? { type: 'table', slideId: deck.slides[index].slideId } : {};
    }

    function tableEdit(kind, fields) {
        const layout = kind.startsWith('table') && !kind.startsWith('tableText');
        return { kind, shape: selectedShape.id, ...layout && tableLayoutTarget(selectedShape), ...fields };
    }

    function separateTableObjects() {
        if (!mayAuthor() || !selectedShape?.table?.textOnly || !selectedShape.table.canSeparateObjects ||
            !selectedShape.table.canEdit || !activeCell) return;
        void runEdit(tableEdit('separateTableObjects', { slideId: deck.slides[index].slideId }));
    }

    function mayEditTableLayout() {
        return mayAuthor() && activeCell && canChangeTableLayout(selectedShape);
    }

    function tableCommandReasons() {
        const { rows, columns } = selectedShape.table;
        const canAddRow = rows.length < 100 && (rows.length + 1) * columns.length <= 2500;
        const canAddColumn = columns.length < 100 && rows.length * (columns.length + 1) <= 2500;
        const selectedCells = objects.get(selectedShape).querySelectorAll('td[data-cell-selected]');
        const canSplit = activeCell.rowSpan > 1 || activeCell.colSpan > 1;
        const rowLimit = canAddRow ? '' : 'Tables can have up to 100 rows and 2,500 cells.';
        const columnLimit = canAddColumn ? '' : 'Tables can have up to 100 columns and 2,500 cells.';
        const fit = canSizeTable(selectedShape) ? '' : 'AutoFit needs an unmerged, untransformed table outside a group.';
        return {
            fitRow: fit, fitColumn: fit,
            rowBefore: rowLimit, rowAfter: rowLimit, columnBefore: columnLimit, columnAfter: columnLimit,
            tableDeleteRow: rows.length > 1 ? '' : 'A table needs at least one row.',
            tableDeleteColumn: columns.length > 1 ? '' : 'A table needs at least one column.',
            tableMerge: selectedCells.length <= 1 ? 'Select at least two cells.' :
                [...selectedCells].some(cell => cell.rowSpan > 1 || cell.colSpan > 1) ? 'Split merged cells in the range first.' : '',
            tableSplit: canSplit ? '' : 'Select a merged cell to split.',
        };
    }

    function tableMenuItems(run) {
        const reasons = tableCommandReasons();
        return [...tableCommands].map(button => {
            const kind = button.dataset.tableCommand;
            return {
                label: button.textContent, disabled: Boolean(reasons[kind]),
                title: reasons[kind] || '', destructive: kind.startsWith('tableDelete'),
                run: () => run(kind),
            };
        });
    }

    function tableAction(kind) {
        if (!mayEditTableLayout() || tableCommandReasons()[kind]) return;
        const { row, column, rowSpan, colSpan } = activeCell;
        if (kind === 'fitRow') return fitTableAxis(selectedShape, 'row', row);
        if (kind === 'fitColumn') return fitTableAxis(selectedShape, 'column', column);
        const edits = {
            rowBefore: ['tableInsertRow', { row }], rowAfter: ['tableInsertRow', { row: row + rowSpan }],
            columnBefore: ['tableInsertColumn', { column }], columnAfter: ['tableInsertColumn', { column: column + colSpan }],
            tableDeleteRow: [kind, { row }], tableDeleteColumn: [kind, { column }],
            tableMerge: [kind, rangeForCells()], tableSplit: [kind, { row, column }],
        };
        if (Object.hasOwn(edits, kind)) void runEdit(tableEdit(...edits[kind]));
    }

    function objectAction(kind) {
        if (!canArrange()) return;
        void runEdit({ kind: kind === 'deleteObject' && selectedShape.table ? 'tableDelete' : kind, shape: selectedShape.id });
    }

    function canStyleShape(shape) {
        return Boolean(shape && canSelectTogether(shape) && !shape.placeholder && !shape.table &&
            shape.drawing?.image == null && !/^(?:line|straightConnector|bentConnector|curvedConnector)/.test(shape.drawing?.geometry));
    }

    function canStyleOutline(shape) {
        return shape?.drawing?.canEditLineStyle === true && canSelectTogether(shape);
    }

    function canStyleLine(shape) {
        return shape?.drawing?.geometry === 'line' && canStyleOutline(shape);
    }

    function canPaint(kind, shape) {
        if (kind === 'shapeFill') return canEditGradient(shape) || canStyleShape(shape) && !shape.drawing?.gradient;
        return kind === 'background' || canStyleShape(shape) || canStyleLine(shape);
    }

    function canEditGradient(shape) {
        return shape?.drawing?.canEditGradient === true && deck.slides[index].slideId > 0;
    }

    function canFlip(shape) {
        return shape?.drawing?.canFlip === true && deck.slides[index].slideId > 0;
    }

    function canCopyObject(shape) {
        if (!shape || !canSelectTogether(shape) || shape.placeholder) return false;
        if (shape.table?.canEdit || shape.drawing?.image != null || shape.drawing?.canCopyLine) return true;
        return canStyleShape(shape) && shape.drawing?.geometry !== 'custom' &&
            shape.paragraphs.every(paragraph => !paragraph.readOnly);
    }

    function objectMessage(message, error = false) {
        objectCommandStatus.toggleAttribute('data-error', error);
        objectCommandStatus.textContent = message;
    }

    function objectCommandBlocked() {
        if (!mayAuthor()) return 'Object editing is currently unavailable.';
        if (composingField || notesCompositionSlide != null) return 'Finish entering text, then try again.';
        if (sizeDraft() || tableSizeDraft) return 'Apply or discard the pending size change, then try again.';
        return '';
    }

    function clipboardBlocked() {
        return objectCommandBlocked() || (savingText || savingNotes || textDirty() || notesDrafts.size
            ? 'Save pending edits, then copy the object again.' : '');
    }

    function duplicateObject(shape) {
        const reason = objectCommandBlocked() || (shape !== selectedShape || !objects.has(shape) || !canCopyObject(shape) ? copyUnavailable : '');
        if (reason) return objectMessage(reason, true);
        objectMessage('');
        void runEdit({ kind: 'copyObject', shape: shape.id });
    }

    function uniqueSlideNumber(id) {
        if (!Number.isInteger(id) || id <= 0) return -1;
        const slides = deck.slides;
        const number = slides.findIndex(slide => slide.slideId === id);
        return number === slides.findLastIndex(slide => slide.slideId === id) ? number : -1;
    }

    function currentCopySource(copy) {
        if (!copy || copy.version !== version) return -1;
        const slide = uniqueSlideNumber(copy.slideId);
        const shapes = deck.slides[slide]?.shapes.filter(shape => shape.id === copy.shape);
        return shapes?.length === 1 && canCopyObject(shapes[0]) ? slide : -1;
    }

    function copyObjectReason(shape) {
        return clipboardBlocked() || (shape !== selectedShape || !canCopyObject(shape) || !objects.has(shape) ? copyUnavailable : '') ||
            (uniqueSlideNumber(deck.slides[index]?.slideId) !== index ? 'This slide has no unique object clipboard address.' : '');
    }

    function copyObjectToClipboard(shape, clipboard) {
        const slide = deck.slides[index];
        const reason = copyObjectReason(shape);
        if (reason) {
            copiedObject = undefined;
            objectMessage(reason, true);
            return false;
        }
        copiedObject = { version, slideId: slide.slideId, shape: shape.id,
            token: crypto.getRandomValues(new Uint32Array(4)).join('-') };
        if (clipboard) writeObjectClipboard(clipboard, copiedObject);
        else {
            // A menu click can write the same clipboard marker as the native Copy shortcut.
            menuClipboardWrite = copiedObject;
            try { document.execCommand?.('copy'); }
            catch { /* The in-presentation Paste command can still use the local copy. */ }
            finally { menuClipboardWrite = undefined; }
        }
        objectMessage('Object copied. Choose a slide and use Paste.');
        return true;
    }

    function writeObjectClipboard(clipboard, copy) {
        clipboard.setData(objectClipboardType, copy.token);
        // Some browsers preserve only standard clipboard types. This marker carries no deck data.
        clipboard.setData('text/html', `<span data-cellbridge-slide-object="${copy.token}"></span>`);
    }

    function pasteObjectReason(slide) {
        return clipboardBlocked() || (!copiedObject ? 'Copy an object from this presentation first.' :
            slide < 0 ? 'The presentation changed. Copy the object again.' :
                uniqueSlideNumber(deck.slides[index]?.slideId) !== index ? 'Choose a destination slide with a unique ID.' : '');
    }

    async function pasteObject() {
        const slide = currentCopySource(copiedObject);
        const reason = pasteObjectReason(slide);
        if (reason) return objectMessage(reason, true);
        objectMessage('');
        const copy = copiedObject;
        const source = deck.slides[slide].shapes.find(shape => shape.id === copy.shape);
        if (await runEdit({ kind: 'copyObject', slide, shape: copy.shape, target: index })) {
            // Only our own acknowledged paste can extend the token to another revision.
            const original = deck.slides[slide]?.shapes.find(shape => shape.id === copy.shape);
            if (copiedObject === copy && deck.slides[slide]?.slideId === copy.slideId &&
                JSON.stringify(source) === JSON.stringify(original)) copy.version = version;
            objectMessage('Object pasted.');
        }
    }

    function focusedObjectTarget(target) {
        if (!selectedShape) return;
        if (target === canvas || target === objects.get(selectedShape) ||
            objectFrame?.contains(target) && target.matches('.object-handle'))
            return selectedShape;
    }

    function clipboardTarget(event) {
        // Firefox can dispatch on body when a non-editable slide control owns focus.
        return event.target === document.body ? document.activeElement : event.target;
    }

    function clipboardCopy(event) {
        if (event.defaultPrevented || !event.clipboardData) return;
        if (menuClipboardWrite) {
            writeObjectClipboard(event.clipboardData, menuClipboardWrite);
            event.preventDefault();
            return;
        }
        const shape = focusedObjectTarget(clipboardTarget(event));
        if (!presenting && shape && !window.CellBridgeMenu?.isOpen && !document.querySelector('dialog[open]') &&
            document.getSelection()?.isCollapsed !== false) {
            if (copyObjectToClipboard(shape, event.clipboardData))
                event.preventDefault();
        } else if (copiedObject) {
            copiedObject = undefined;
            objectMessage('');
        }
    }

    function clipboardPaste(event) {
        if (event.defaultPrevented || !event.clipboardData || !deck || presenting ||
            window.CellBridgeMenu?.isOpen || document.querySelector('dialog[open]') ||
            document.getSelection()?.isCollapsed === false) return;
        const target = clipboardTarget(event);
        if (target !== canvas && target !== rail.children[index] && !focusedObjectTarget(target)) return;
        if (copiedObject) {
            const token = event.clipboardData.getData(objectClipboardType);
            if (token ? token === copiedObject.token : event.clipboardData.getData('text/html')
                .includes(`data-cellbridge-slide-object="${copiedObject.token}"`)) {
                event.preventDefault();
                void pasteObject();
                return;
            }
            copiedObject = undefined;
            objectMessage('');
        }
        transferPicture(event, event.clipboardData);
    }

    function pasteMenuItem(run) {
        const stale = copiedObject && currentCopySource(copiedObject) < 0;
        const title = !copiedObject ? 'Copy an object from this presentation first.' : stale ? 'The presentation changed. Copy the object again.' :
            'Paste an object copied in this presentation.';
        return { label: 'Paste', icon: objectMenuIcon('M9 5H5v16h14V5h-4M9 3h6v4H9zM9 12h6m-6 4h4'),
            shortcut: commandModifier + 'V', title, run, disabled: !mayAuthor() || !copiedObject || stale };
    }

    function objectCopyMenuItems(shape, onObject) {
        if (!canCopyObject(shape)) return [];
        return [
            { label: 'Duplicate object', icon: duplicateObjectButton.querySelector('svg'), shortcut: commandModifier + 'D',
                title: 'Duplicate this object.',
                run: onObject(() => duplicateObject(shape)) },
            { label: 'Copy', icon: objectMenuIcon('M8 8h13v13H8zM5 16H3V3h13v2'), shortcut: commandModifier + 'C',
                title: 'Copy this object within the presentation.',
                run: onObject(() => copyObjectToClipboard(shape)) },
            pasteMenuItem(onObject(pasteObject)),
        ];
    }

    function paintMenuItem(kind, onTarget, shape) {
        return { label: paintChoices[kind][0] + '…', title: paintChoices[kind][0],
            icon: objectMenuIcon(kind === 'shapeOutline' ? 'M4 4h16v16H4zM8 8h8v8H8z' :
                'M3 12l9-9 8 8-9 9zM5 12h13M6 3l7 7M20 15q-4 5 0 6 4-1 0-6z'),
            disabled: !mayAuthor(), run: onTarget(() => openPaintTools(kind, shape)) };
    }

    function slideContentMenuItems(onSlide) {
        const items = [pasteMenuItem(onSlide(pasteObject)), paintMenuItem('background', onSlide)];
        if (canRenameSection(deck.slides[index])) items.push({
            label: 'Rename section', shortcut: 'F2', icon: thumbnailMenuIcon('M4 16l-1 5 5-1L21 7l-4-4zM14 6l4 4'),
            run: onSlide(() => renameSection(rail.children[index])),
        });
        return items;
    }

    function paintDraftDirty() {
        return Boolean(paintEdit && paintTools.open && (paintEdit.hex.value !== paintEdit.initial ||
            paintEdit.gradient && (gradientForm.matches(':invalid') ||
                JSON.stringify(paintEdit.gradient) !== paintEdit.initialGradient)));
    }

    function openPaintTools(kind, shape, trigger = document.activeElement, gradient = false) {
        const slide = deck.slides[index];
        if (!mayAuthor() || !slide || !canPaint(kind, shape) || !canOpenSlidePanel()) return;
        const [label, reset, readColor] = paintChoices[kind];
        const current = readColor(shape, slide);
        const anchor = shape && canvas.contains(trigger) ? objects.get(shape) : trigger;
        byId('slide-paint-label').textContent = label;
        paintReset.textContent = reset;
        const { first, hex } = window.CellBridgeColors.render(paintPalette,
            colorHex.test(current) ? current.toLowerCase() : '', applyPaint, 'slide-paint');
        paintEdit = { kind, shape, slide, version, anchor, hex, initial: hex.value };
        const supportsGradient = kind === 'shapeFill' && canEditGradient(shape);
        // A grouped solid fill can become a gradient. Plain color edits on that
        // group member are available only when replacing an existing gradient.
        fillModes.hidden = !supportsGradient || !canStyleShape(shape) && !shape.drawing.gradient;
        showGradient(supportsGradient && (fillModes.hidden || gradient || Boolean(shape.drawing.gradient)));
        if (anchor.matches('[data-slide-paint]')) anchor.setAttribute('aria-expanded', 'true');
        window.CellBridgePanel.open(paintTools, anchor, {
            side: canvas.contains(anchor) || rail.contains(anchor) ? 'right' : 'bottom',
            avoid: shape ? () => objects.get(shape)?.getBoundingClientRect() : undefined,
            keepOpen: paintDraftDirty,
        });
        paintTools.scrollTop = 0;
        (gradientForm.hidden ? first : gradientAngle).focus({ preventScroll: true });
    }

    function closePaintTools(restoreFocus = false) {
        if (!paintEdit) return;
        const { anchor } = paintEdit;
        const hadFocus = paintTools.contains(document.activeElement);
        if (anchor.matches('[data-slide-paint]')) anchor.setAttribute('aria-expanded', 'false');
        clearGradientPreview();
        paintEdit = undefined;
        paintTools.close();
        updateDraftWarning();
        if (restoreFocus && hadFocus) {
            const target = anchor.isConnected && !anchor.matches(':disabled') ? anchor : canvas;
            target.focus({ preventScroll: true });
        }
    }

    function applyPaint(color, gradient) {
        const edit = paintEdit;
        if (!edit || !paintTools.open) return false;
        const reason = edit.slide !== deck.slides[index] || edit.shape && edit.shape !== selectedShape
            ? 'The selection changed. Return to the original slide and object or close the color tools.'
            : edit.version !== version ? 'The presentation changed. Reopen the color tools.' : objectCommandBlocked();
        if (reason) {
            objectMessage(reason, true);
            return false;
        }
        if (gradient && !canEditGradient(edit.shape)) return false;
        closePaintTools(true);
        objectMessage('');
        if (gradient) void runEdit({ kind: 'shapeGradient', shape: edit.shape.id, slideId: edit.slide.slideId, gradient });
        else void runEdit({ kind: edit.kind, color: color === 'none' ? color : color.toUpperCase(),
            ...(edit.shape && { shape: edit.shape.id }) });
    }

    function showGradient(show) {
        byId('slide-fill-solid').setAttribute('aria-pressed', String(!show));
        byId('slide-fill-gradient').setAttribute('aria-pressed', String(show));
        paintPalette.hidden = paintReset.hidden = show;
        gradientForm.hidden = !show;
        if (!show) return clearGradientPreview();
        if (!paintEdit.gradient) {
            const { drawing } = paintEdit.shape;
            const start = tablePaintHex.test(drawing.fill) ? drawing.fill.toUpperCase() : '#2058AE';
            const end = start.startsWith('#FFFFFF') ? '#2058AE' : '#FFFFFF';
            const source = drawing.gradient ?? { angle: 0, scaled: true,
                stops: [{ offset: 0, color: start }, { offset: 1, color: end }] };
            const stops = source.stops.map(({ offset, color }) => ({ offset, color: color.toUpperCase() }));
            paintEdit.gradient = { angle: source.angle, scaled: source.scaled, stops };
            paintEdit.initialGradient = JSON.stringify(paintEdit.gradient);
            gradientAngle.value = source.angle;
            gradientScaled.checked = source.scaled;
            selectGradientStop(0);
        } else updateGradient();
    }

    // PowerPoint stores stop positions in thousandths of a percent.
    const stopPercent = offset => Number((offset * 100).toFixed(3));

    function selectGradientStop(i) {
        const { stops } = paintEdit.gradient;
        const { color, offset } = stops[i];
        gradientStop.replaceChildren(...stops.map((stop, n) =>
            new Option(`Stop ${n + 1} · ${stopPercent(stop.offset)}%`, n)));
        gradientStop.selectedIndex = i;
        gradientPosition.min = stopPercent(stops[i - 1]?.offset ?? 0);
        gradientPosition.max = stopPercent(stops[i + 1]?.offset ?? 1);
        gradientPosition.value = stopPercent(offset);
        gradientColor.value = color.slice(0, 7);
        gradientOpacity.value = Number((parseInt(color.slice(7) || 'FF', 16) * 100 / 255).toFixed(2));
        updateGradient();
    }

    function updateGradient() {
        const { shape, gradient } = paintEdit;
        const { stops } = gradient;
        const i = gradientStop.selectedIndex;
        const stop = stops[i];
        const position = gradientPosition.valueAsNumber;
        const angle = gradientAngle.valueAsNumber;
        gradientAngle.setCustomValidity(angle >= 360 ? 'Enter an angle below 360°.' : '');
        const error = !gradientAngle.validity.valid ? 'Enter an angle from 0° to less than 360°.' :
            !gradientPosition.validity.valid ? `Enter a position from ${gradientPosition.min}% to ${gradientPosition.max}%.` :
            !gradientOpacity.validity.valid ? 'Enter an opacity from 0% to 100%.' : '';
        byId('gradient-error').textContent = error;
        gradientStop.disabled = Boolean(error);
        gradientAdd.disabled = Boolean(error) || stops.length >= 32;
        gradientRemove.disabled = Boolean(error) || stops.length <= 2;
        byId('gradient-apply').disabled = Boolean(error);
        if (!error) {
            gradient.angle = angle;
            gradient.scaled = gradientScaled.checked;
            const alpha = Math.round(gradientOpacity.valueAsNumber * 255 / 100);
            const suffix = alpha === 255 && stop.color.length === 7 ? '' : alpha.toString(16).padStart(2, '0');
            stop.color = (gradientColor.value + suffix).toUpperCase();
            stop.offset = Math.round(position * 1000) / 100000;
            gradientStop.options[i].textContent = `Stop ${i + 1} · ${stopPercent(stop.offset)}%`;
            const ramp = byId('gradient-ramp');
            const colors = stops.map(({ color, offset }) => `${color} ${stopPercent(offset)}%`);
            ramp.style.setProperty('--gradient', `linear-gradient(to right in srgb, ${colors.join(', ')})`);
            ramp.style.setProperty('--position', stopPercent(stop.offset) + '%');
            // Only replace the canvas artwork. The deck and thumbnail stay at the saved revision.
            const box = objects.get(shape);
            if (box && selectedShape === shape && paintEdit.version === version) {
                const preview = renderDrawing({ ...shape, drawing: { ...shape.drawing, gradient } });
                if (preview) {
                    box.querySelector('.shape-drawing')?.remove();
                    box.prepend(preview);
                    paintEdit.preview = preview;
                }
            }
        }
        updateDraftWarning();
    }

    function clearGradientPreview() {
        if (!paintEdit?.preview?.isConnected) return;
        const drawing = renderDrawing(paintEdit.shape);
        if (drawing) paintEdit.preview.replaceWith(drawing);
        else paintEdit.preview.remove();
        paintEdit.preview = undefined;
    }

    function addGradientStop() {
        const { stops } = paintEdit.gradient;
        // Split the widest interval so repeated additions leave room for every stop.
        let i = 1;
        for (let n = 2; n < stops.length; n++) {
            if (stops[n].offset - stops[n - 1].offset > stops[i].offset - stops[i - 1].offset) i = n;
        }
        const left = stops[i - 1], right = stops[i];
        const offset = Math.round((left.offset + right.offset) * 50000) / 100000;
        const channels = left.color.length === 9 || right.color.length === 9 ? 4 : 3;
        let color = '#';
        for (let n = 0; n < channels; n++) {
            const channel = stop => parseInt(stop.color.slice(1 + n * 2, 3 + n * 2) || 'FF', 16);
            color += Math.round((channel(left) + channel(right)) / 2).toString(16).padStart(2, '0');
        }
        stops.splice(i, 0, { offset, color: color.toUpperCase() });
        selectGradientStop(i);
        gradientStop.focus();
    }

    function objectMenuIcon(path) {
        const icon = svgElement('svg', { viewBox: '0 0 24 24', 'aria-hidden': 'true' });
        icon.append(svgElement('path', { d: path }));
        return icon;
    }

    function boundsMenuItem(run) {
        return { label: 'Size and position', run, icon: objectMenuIcon('M8 3H3v5m13-5h5v5M3 16v5h5m8 0h5v-5M8 8h8v8H8z') };
    }

    function flipMenuItems(shape, onObject) {
        const slide = deck.slides[index];
        if (!canFlip(shape)) return [];
        return [
            ['horizontal', 'Flip horizontal', 'M12 2v20M3 5l6 14H3zM21 5l-6 14h6z'],
            ['vertical', 'Flip vertical', 'M2 12h20M5 3l14 6V3zM5 21l14-6v6z'],
        ].map(([type, label, path]) => ({
            id: 'flip-' + type, label, icon: objectMenuIcon(path), aliases: 'mirror reflect object shape picture ' + type + 'ly',
            run: onObject(() => {
                if (slide !== deck.slides[index] || !objects.has(shape) || gesture || !canOpenSlidePanel()) return;
                const reason = objectCommandBlocked();
                if (reason) return objectMessage(reason, true);
                void runEdit({ kind: 'flip', type, slideId: slide.slideId, shape: shape.id });
            }),
        }));
    }

    function objectMenuItems(shape, onObject) {
        const items = objectCopyMenuItems(shape, onObject);
        const add = group => {
            if (items.length) items.push(null);
            items.push(...group);
        };
        const picture = pictureMenuItems(shape, onObject);
        if (picture.length) add(picture);
        if (canAddShapeText(shape)) add([{ label: 'Add text', icon: addTextButton.querySelector('svg'),
            run: onObject(() => beginShapeText(shape)) }]);
        if (shape.canEditTextBox === true) add([{ label: 'Text layout', icon: textToolsButton.querySelector('svg'),
            run: onObject(() => textToolsButton.click()) }]);
        if (canStyleShape(shape) || canStyleLine(shape) || canEditGradient(shape)) {
            const styles = ['shapeFill', 'shapeOutline'].filter(kind => canPaint(kind, shape))
                .map(kind => paintMenuItem(kind, onObject, shape));
            if (canStyleOutline(shape)) styles.push({ label: outlineStyleLabel(shape) + '…',
                icon: lineStyleButton.querySelector('svg'), run: onObject(() => openLineStyleEditor(shape)) });
            add(styles);
        }
        if (shape.chart) items.push({ label: 'Chart data', run: onObject(() => objects.get(shape).querySelector('.slide-chart-data').click()) });
        const bounds = canEditObjectBounds(shape);
        const transforms = flipMenuItems(shape, onObject);
        if (bounds) transforms.unshift(boundsMenuItem(onObject(() => openObjectBoundsEditor(shape))));
        if (transforms.length) add(transforms);
        if (canArrange() || bounds && !shape.chart) add(arrangeMenuItems(onObject(objectAction)));
        return items;
    }

    function arrangeMenuItems(run) {
        const available = canArrange();
        return [
            ['bringForward', 'Bring forward', 'M3 20h9v-8H3zm15-2V5m-4 4 4-4 4 4'],
            ['sendBackward', 'Send backward', 'M3 4h9v8H3zm15 2v13m-4-4 4 4 4-4'],
            ['bringToFront', 'Bring to front', 'M3 20h9v-8H3zm15-4V6m-4 4 4-4 4 4M14 2h8'],
            ['sendToBack', 'Send to back', 'M3 4h9v8H3zm15 4v10m-4-4 4 4 4-4m-8 8h8'],
            ['deleteObject', selectedShape.table ? 'Delete table' : 'Delete object', 'M4 6h16M9 6V3h6v3m3 0-1 15H7L6 6m4 4v7m4-7v7'],
        ].map(([kind, label, icon]) => ({
            id: kind, label, icon: objectMenuIcon(icon), disabled: !available, destructive: kind === 'deleteObject',
            title: available ? label : kind === 'deleteObject' ?
                'Grouped objects cannot be deleted here.' : 'Layer order is fixed inside a group.',
            run: () => run(kind),
        }));
    }

    function alignMenuItems(prefix = 'Align') {
        const selection = selectedObjects;
        return [
            ['left', 'M3 3v18m4-15h13v4H7zm0 8h8v4H7z'],
            ['center', 'M12 3v3m0 4v4m0 4v3M5 6h14v4H5zm3 8h8v4H8z'],
            ['right', 'M21 3v18M4 6h13v4H4zm5 8h8v4H9z'],
            ['top', 'M3 3h18M6 7h4v13H6zm8 0h4v8h-4z'],
            ['middle', 'M3 12h3m4 0h4m4 0h3M6 5h4v14H6zm8 3h4v8h-4z'],
            ['bottom', 'M3 21h18M6 4h4v13H6zm8 5h4v8h-4z'],
        ].map(([direction, icon]) => ({
            id: 'align-' + direction, label: `${prefix} ${direction}`, icon: objectMenuIcon(icon),
            run: () => { if (selectedObjects === selection) alignSelectedObjects(direction); },
        }));
    }

    function slideCommandReason(node) {
        if (!node.disabled) return;
        if (!deck) return 'Load a presentation first.';
        if (node === byId('save') && session.saveBlock) return session.saveBlock;
        if (authoring) return 'Wait for the save to finish.';
        if (!deck.slides.length && ![newSlideButton, layoutButton].includes(node)) return 'Add a slide first.';
        if (!canEdit) return 'This presentation is read-only.';
        if (!mayAuthor()) return 'Editing is temporarily unavailable.';
        if (node === linkButton) return 'Select one editable text box, shape or picture that supports hyperlinks.';
        if ([newSlideButton, layoutButton, changeLayoutButton, duplicateSlideButton, deleteSlideButton].includes(node)) {
            if (deck.slideManagementReadOnly) return 'Slide management is read-only in this presentation.';
            if (node === changeLayoutButton) return node.title;
            if (node === deleteSlideButton) return 'Keep at least one slide.';
            return 'Presentations can have up to 256 slides.';
        }
        if (node === tableToolsButton || tableTools.contains(node)) {
            if (!activeCell) return 'Select an editable table cell.';
            if (!canChangeTableLayout(selectedShape)) return byId('table-text-only').textContent;
            return node.title || undefined;
        }
        if (activeCell && node.dataset.list) return 'Lists are unavailable in table cells.';
        if (node === textToolsButton || textTools.contains(node)) return 'Select editable text or a shape with text.';
        if (formatTools.contains(node)) return formatReason.textContent;
        if (node === objectActions || node === alignObjects || node === duplicateObjectButton) return node.title;
        if (node.dataset.slidePaint) return 'Select an editable shape.';
    }

    function slideTitle(slide) {
        const title = slide.shapes.find(shape => shape.placeholder === 'Title' || shape.role === -1 || shape.id === -1);
        const firstText = shape => shape?.paragraphs.find(paragraph => paragraph.text.trim())?.text;
        const text = firstText(title) ?? firstText(slide.shapes.find(firstText));
        return text?.trim().slice(0, 120).replace(/\s+/g, ' ');
    }

    function slideNavigation(slide, number) {
        const title = slideTitle(slide);
        const label = 'Slide ' + (number + 1);
        return {
            id: 'slide-' + (slide.slideId ?? 'index-' + number), navigate: true, icon: 'slide',
            label: title ? label + ' · ' + title : label, description: slide.sectionName,
            aliases: `go to ${label} jump to page ${number + 1} ${slide.sectionName ? 'section ' + slide.sectionName : ''}`,
            disabled: Boolean(authoring), reason: authoring ? 'Wait for the save to finish.' : undefined,
            run: () => {
                if (authoring || presenting || composingField || notesCompositionSlide != null ||
                    deck.slides[number] !== slide || number === index) return;
                selectSlide(number);
                if (document.activeElement === document.body) rail.children[number].focus({ preventScroll: true });
            },
        };
    }

    function objectPaletteCommands(items, shape) {
        const box = objects.get(shape);
        const onObject = run => (...args) => {
            if (selectedShape === shape && box.isConnected && mayAuthor()) run(...args);
        };
        items.push(...pictureMenuItems(shape, onObject), ...flipMenuItems(shape, onObject));
        if (canEditGradient(shape)) items.push({ id: 'shape-gradient', label: 'Gradient fill',
            aliases: 'linear shape color stops opacity', icon: 'shape', submenu: true,
            run: onObject(() => openPaintTools('shapeFill', shape, box, true)) });
        const field = fields.get(activeParagraph) ?? box.querySelector('textarea:not([readonly])');
        if (field && !canAddShapeText(shape)) items.push({ id: 'edit-object-text', label: 'Edit object text', aliases: 'shape text box',
            icon: 'edit', run: onObject(() => field.focus({ preventScroll: true })) });
        if (shape.chart) items.push({ id: 'chart-data', label: 'Chart data', aliases: 'edit graph values labels series names categories',
            icon: 'table', submenu: true, run: onObject(() => box.querySelector('.slide-chart-data').click()) });
        if (canEditObjectBounds(shape)) items.push({
            ...boundsMenuItem(onObject(() => openObjectBoundsEditor(shape))),
            id: 'object-bounds', aliases: 'resize move object shape width height coordinates', submenu: true,
        });
        if (canTransform(shape, 'rotate')) items.push({ id: 'rotate-object', label: 'Rotate object 90° clockwise',
            aliases: 'turn shape right', icon: 'shape', run: onObject(() => turnObject(shape, 90)) });
        if (canCopyObject(shape)) {
            const reason = copyObjectReason(shape);
            items.push({ id: 'copy-object', label: 'Copy object', aliases: 'copy shape to another slide',
                icon: 'copy', shortcut: commandModifier + 'c', disabled: Boolean(reason), reason,
                run: onObject(() => copyObjectToClipboard(shape)) });
        }
        if (canArrange()) {
            for (const item of arrangeMenuItems(onObject(objectAction))) {
                items.push({ ...item, aliases: item.destructive ? 'remove shape' : 'arrange object layer order' });
            }
        }
    }

    document.addEventListener('editorcommands', ({ detail }) => {
        const { items, suggested, origin } = detail;
        detail.reason = slideCommandReason;
        if (!deck || presenting) return;
        const slide = deck.slides[index];
        items.push(...deck.slides.map(slideNavigation));
        if (!mayAuthor()) {
            suggested.push(presentButton, findButton, notesToggle, 'zoom', 'download-copy');
            return;
        }
        for (const [type, name] of slideLayouts) {
            if (!layoutButton.disabled) items.push({ id: 'insert-layout-' + type, label: 'New slide · ' + name,
                aliases: 'insert slide with layout', icon: 'plus', run: () => applySlideLayout(type, false, slide) });
            if (!changeLayoutButton.disabled) items.push({ id: 'change-layout-' + type, label: 'Change slide layout · ' + name,
                aliases: 'apply layout to current slide', icon: 'slide', run: () => applySlideLayout(type, true, slide) });
        }
        if (!slide) {
            suggested.push(newSlideButton, layoutButton);
            return;
        }
        if (canRenameSection(slide)) items.push({
            id: 'rename-section', label: 'Rename section', description: slide.sectionName, icon: 'slide',
            run: () => { if (deck.slides[index] === slide) renameSection(rail.children[index]); },
        });
        for (const [kind, aliases] of [['append', 'insert new slide at end'], ['earlier', 'move slide up'], ['later', 'move slide down']]) {
            if (slideActionAvailable(kind)) items.push({ id: 'slide-' + kind, icon: kind === 'append' ? 'plus' : 'arrow',
                aliases, ...slideMenuItem(kind, () => { if (deck.slides[index] === slide) slideAction(kind); }) });
        }
        for (const [type, label] of lineTypes) {
            items.push({ id: 'insert-' + type, label: 'Insert ' + label.toLowerCase(), aliases: 'shape line connector',
                icon: 'shape', run: () => {
                    if (deck.slides[index] === slide) void runEdit({ kind: 'insertShape', type });
                } });
        }
        if (copiedObject) {
            const reason = pasteObjectReason(currentCopySource(copiedObject));
            items.push({ id: 'paste-object', label: 'Paste object', aliases: 'paste copied shape', icon: 'copy',
                shortcut: commandModifier + 'v', disabled: Boolean(reason), reason,
                run: () => { if (deck.slides[index] === slide) void pasteObject(); } });
        }
        if (selectedShape) objectPaletteCommands(items, selectedShape);
        if (!alignObjects.disabled) items.push(...alignMenuItems('Align objects'));
        if (origin === notesText || rail.contains(origin) || !selectedObjects.length && !activeParagraph) {
            suggested.push(duplicateSlideButton, newSlideButton, changeLayoutButton, notesToggle, presentButton, 'insert-text-box');
        } else if (activeCell) {
            suggested.push(tableEditCell, tableToolsButton, 'bold', 'font-size', 'text-color',
                'table-fill', tableHeight, tableWidth, duplicateObjectButton);
        } else if (selectedObjects.length > 1) {
            suggested.push(alignObjects, 'align-left', 'align-center', 'align-middle', 'align-top');
        } else if (canStyleOutline(selectedShape) && !activeParagraph) {
            suggested.push(lineStyleButton, 'slidePaint-shapeOutline', 'object-bounds', duplicateObjectButton);
        } else if (canEditPicture(selectedShape)) {
            suggested.push('replace-image', 'picture-crop', 'picture-alt', 'object-bounds', duplicateObjectButton);
        } else if (activeParagraph) {
            suggested.push('bold', 'font-size', 'text-color', textToolsButton, 'character-spacing', 'bullets', duplicateObjectButton, 'object-bounds');
        } else {
            if (!addTextButton.disabled) suggested.push(addTextButton);
            if (!textToolsButton.disabled) suggested.push(textToolsButton);
            suggested.push('chart-data', 'edit-object-text', duplicateObjectButton, 'object-bounds', 'copy-object', objectActions);
        }
        if (!linkButton.disabled && canvas.contains(origin)) suggested.push(linkButton);
    });

    function showObjectMenu(event) {
        const menu = window.CellBridgeMenu;
        const { target } = event;
        const handle = target.closest('.object-handle');
        if (!menu || !mayAuthor() || event.defaultPrevented ||
            (!handle && target.closest('textarea, input, select, button, [contenteditable]'))) return;
        const selection = window.getSelection();
        if (event.type === 'contextmenu' && selection && !selection.isCollapsed &&
            selection.getRangeAt(0).intersectsNode(target)) return;
        if (target === canvas) {
            const slide = deck.slides[index];
            const onSlide = run => () => { if (deck.slides[index] === slide && mayAuthor()) run(); };
            canvas.focus({ preventScroll: true });
            menu.open({ anchor: canvas, event, id: 'slide-canvas-menu',
                label: 'Slide actions', items: slideContentMenuItems(onSlide) });
            return;
        }
        const box = handle ? objects.get(selectedShape) : target.closest('.shape.selectable');
        if (!box) return;
        const shape = [...objects.keys()].find(shape => objects.get(shape) === box);
        const cell = target.closest('td[data-row][data-column]');
        if (!shape || cell && !shape.table?.canEdit) return;
        const anchor = cell ?? handle ?? box;
        selectObject(shape);
        const row = Number(cell?.dataset.row), column = Number(cell?.dataset.column);
        if (cell && (row !== activeCell?.row || column !== activeCell.column)) selectCell(row, column);

        const onObject = run => (...args) => {
            if (anchor.isConnected && objects.get(shape) === box && selectedShape === shape && mayAuthor() &&
                (!cell || activeCell?.row === row && activeCell.column === column)) run(...args);
        };
        const items = [];
        if (cell) {
            items.push({ label: 'Edit cell', run: onObject(() => openCellEditor()) });
            if (canChangeTableLayout(shape)) items.push(null, ...tableMenuItems(onObject(tableAction)));
            if (shape.table.canSeparateObjects) items.push(null, { label: 'Separate objects', run: onObject(separateTableObjects) });
            const copyItems = objectCopyMenuItems(shape, onObject);
            if (copyItems.length) items.push(null, ...copyItems);
        } else {
            const field = box.querySelector('textarea:not([readonly])');
            if (field && !canAddShapeText(shape)) items.push({ label: 'Edit text', run: onObject(() => field.focus({ preventScroll: true })) });
            const actions = objectMenuItems(shape, onObject);
            if (items.length && actions.length) items.push(null);
            items.push(...actions);
        }
        if (!items.length) return;
        anchor.focus({ preventScroll: true });
        menu.open({
            anchor, event, id: cell ? 'slide-cell-menu' : 'slide-object-menu',
            label: cell ? 'Table cell actions' : 'Object actions', items,
        });
    }

    function canEditPicture(shape) {
        return shape?.drawing?.canEditPicture === true && shape.drawing.image != null &&
            !shape.groupPath && !shape.groupMatrix && validObjectSize(shape);
    }

    function pictureAvailable(shape) {
        return canEditPicture(shape) && shape === selectedShape && objects.get(shape)?.isConnected &&
            !objectCommandBlocked() && !peerRefreshPending && !session.saveBlock && !cellDraft;
    }

    function pictureCurrent(target) {
        return target.version === version && target.slide === deck.slides[index] && pictureAvailable(target.shape);
    }

    function pictureMenuItems(shape, onObject) {
        if (pictureDraft || !pictureAvailable(shape)) return [];
        const revision = version;
        return ['replace-image', 'picture-crop', 'picture-alt'].map(id => ({
            id, label: byId(id).getAttribute('aria-label'), icon: byId(id).querySelector('svg'),
            aliases: id === 'picture-alt' ? 'image description accessibility' : 'image photo',
            run: onObject(() => { if (revision === version) beginPictureEdit(id, shape); }),
        }));
    }

    function pictureDraftDirty() {
        if (!pictureDraft) return false;
        const { shape, crop } = pictureDraft;
        return crop ? Object.keys(crop).some(edge => crop[edge] !== (shape.drawing.crop?.[edge] ?? 0)) :
            pictureAlt.value !== pictureDraft.initial;
    }

    function pictureCommand({ shape, crop }) {
        return crop ? { kind: 'pictureCrop', shape: shape.id, crop } :
            { kind: 'pictureAlt', shape: shape.id, text: pictureAlt.value };
    }

    function canSavePictureDraft() {
        return pictureDraftDirty() && !byId('picture-apply').disabled && pictureCurrent(pictureDraft);
    }

    function beginPictureEdit(id, shape) {
        if (pictureDraft || gesture || !pictureAvailable(shape) || !canOpenSlidePanel()) return;
        const draft = { shape, slide: deck.slides[index], number: index, version };
        if (id === 'replace-image') {
            pickedImage = { slide: draft.slide, replacement: { ...draft, frame: objectFrame } };
            byId('image-file').click();
            return;
        }
        if (id === 'picture-crop') {
            draft.crop = { ...noCrop, ...shape.drawing.crop };
            // The source canvas includes any blank margins imported from PowerPoint.
            draft.extent = Object.fromEntries(Object.entries(draft.crop).map(([edge, value]) => [edge, Math.min(0, value)]));
            const preview = renderPicture(shape.drawing);
            if (!preview) return;
            const scale = Math.min(46 / shape.width, 32 / shape.height);
            preview.style.width = shape.width * scale + 'px';
            preview.style.height = shape.height * scale + 'px';
            preview.style.transform = pictureFlip(shape.drawing);
            picturePreview.replaceChildren(preview);
        } else {
            pictureAlt.value = shape.drawing.altText ?? '';
            draft.initial = pictureAlt.value;
        }
        pictureDraft = draft;
        updateControls();
        (draft.layer?.querySelector('button') ?? pictureAlt).focus({ preventScroll: true });
    }

    function closePictureEdit(focus) {
        const draft = pictureDraft;
        if (!draft) return;
        draft.layer?.remove();
        pictureDraft = undefined;
        picturePreview.replaceChildren();
        pictureAlt.value = '';
        updateDraftWarning();
        updateControls();
        if (focus) objects.get(selectedShape)?.focus({ preventScroll: true });
    }

    async function applyPictureEdit() {
        const draft = pictureDraft;
        if (!draft || draft.saving || !pictureCurrent(draft) || draft.drag || byId('picture-apply').disabled) return;
        if (!pictureDraftDirty()) return closePictureEdit(true);
        draft.saving = true;
        const saved = await runEdit(pictureCommand(draft));
        draft.saving = false;
        if (saved) closePictureEdit(document.activeElement === document.body || pictureTools.contains(document.activeElement));
        else updatePictureTools();
    }

    function positionPictureTools() {
        if (pictureTools.hidden) return;
        const bounds = stage.getBoundingClientRect();
        const anchor = objects.get(pictureDraft?.shape ?? selectedShape)?.getBoundingClientRect() ?? bounds;
        const { width, height } = pictureTools.getBoundingClientRect();
        const gap = pictureDraft ? 10 : 54;
        const above = anchor.top - bounds.top, below = bounds.bottom - anchor.bottom;
        const y = above >= height + gap || above > below ? anchor.top - gap - height : anchor.bottom + gap;
        // Keep the middle grip reachable when a full-slide picture leaves no space outside.
        const x = Math.max(above, below) < height + gap ? anchor.right - width - 18 :
            (anchor.left + anchor.right - width) / 2;
        pictureTools.style.left = Math.max(8, Math.min(window.innerWidth - width - 8,
            Math.max(bounds.left + 4, Math.min(x, bounds.right - width - 4)))) + 'px';
        pictureTools.style.top = Math.max(bounds.top + 4, Math.min(y, bounds.bottom - height - 4)) + 'px';
    }

    function updatePictureTools() {
        const draft = pictureDraft;
        pictureTools.hidden = presenting || (!draft && !pictureAvailable(selectedShape));
        if (pictureTools.hidden) return;
        byId('picture-actions').hidden = Boolean(draft);
        byId('picture-edit').hidden = !draft;
        pictureAlt.hidden = !draft || Boolean(draft.crop);
        picturePreview.hidden = byId('picture-reset').hidden = !draft?.crop;
        let message = '';
        if (draft) {
            const stale = draft.version !== version || deck.slides[draft.number] !== draft.slide || peerRefreshPending;
            const selected = draft.shape === selectedShape && deck.slides[index] === draft.slide;
            const locked = !pictureCurrent(draft) || Boolean(draft.saving);
            byId('picture-resume').hidden = selected || stale || draft.saving;
            byId('picture-cancel').disabled = Boolean(draft.saving);
            pictureAlt.readOnly = byId('picture-reset').disabled = locked;
            const tooLong = !draft.crop && pictureAlt.value.length > pictureAlt.maxLength;
            byId('picture-apply').disabled = locked || tooLong || Boolean(draft.drag);
            if (!draft.saving && stale) message = 'The slide changed. Cancel and reopen picture tools.';
            else if (tooLong) message = 'Use up to 1,000 characters.';
            if (draft.crop && selected) {
                if (!draft.layer?.isConnected) createCropLayer(draft);
                for (const handle of draft.layer.querySelectorAll('button')) handle.disabled = locked;
                previewCrop(draft);
            }
            updateSaveStatus();
        }
        byId('picture-status').textContent = message;
        positionPictureTools();
    }

    function pictureFlip(drawing) {
        return `scale(${drawing.flipHorizontal ? -1 : 1}, ${drawing.flipVertical ? -1 : 1})`;
    }

    function createCropLayer(draft) {
        const { drawing } = draft.shape;
        const layer = draft.layer = document.createElement('div');
        layer.className = 'picture-crop';
        layer.style.transform = pictureFlip(drawing);
        const source = renderPicture({ ...drawing, crop: draft.extent, altText: '' });
        const frame = document.createElement('div');
        frame.className = 'picture-crop-window';
        layer.append(source, frame);
        objectFrame.append(layer);
        for (const edge of Object.keys(pictureEdges)) {
            const handle = document.createElement('button');
            handle.type = 'button';
            handle.dataset.crop = edge;
            handle.setAttribute('aria-label', 'Crop ' + edge);
            handle.setAttribute('aria-keyshortcuts', 'ArrowUp ArrowDown ArrowLeft ArrowRight Enter Escape');
            handle.title = 'Drag or use arrow keys to crop. Shift for larger steps. Enter to apply, Esc to cancel.';
            frame.append(handle);
        }
        layer.addEventListener('keydown', pictureKey);
        layer.addEventListener('pointerdown', event => {
            const edge = event.target.dataset.crop;
            if (!edge || event.button !== 0 || !pictureCurrent(draft) || draft.drag) return;
            event.preventDefault();
            event.target.focus({ preventScroll: true });
            layer.setPointerCapture?.(event.pointerId);
            draft.drag = { edge, start: event, initial: draft.crop };
            byId('picture-apply').disabled = true;
        });
        function drag(event) {
            if (!draft.drag || draft.drag.start.pointerId !== event.pointerId) return;
            const { edge, start, initial } = draft.drag;
            const { width, height } = canvas.getBoundingClientRect();
            if (event.type === 'pointercancel' || event.type === 'lostpointercapture' || !pictureCurrent(draft)) {
                draft.crop = initial;
            } else if (width && height) {
                // Invert the frame rotation before converting screen deltas to source fractions.
                const angle = (drawing.rotation ?? 0) * Math.PI / 180;
                const x = event.clientX - start.clientX, y = event.clientY - start.clientY;
                adjustCrop(draft, initial, edge,
                    (x * Math.cos(angle) + y * Math.sin(angle)) * deck.width / (width * draft.shape.width),
                    (y * Math.cos(angle) - x * Math.sin(angle)) * deck.height / (height * draft.shape.height));
            }
            if (event.type !== 'pointermove') draft.drag = undefined;
            updatePictureTools();
            updateDraftWarning();
        }
        for (const type of ['pointermove', 'pointerup', 'pointercancel', 'lostpointercapture']) layer.addEventListener(type, drag);
    }

    function adjustCrop(draft, initial, edge, dx, dy) {
        const { extent, shape: { drawing } } = draft;
        const opposite = pictureEdges[edge];
        const horizontal = edge === 'left' || edge === 'right';
        const flip = horizontal ? drawing.flipHorizontal : drawing.flipVertical;
        const delta = (horizontal ? dx : dy) * (1 - extent[edge] - extent[opposite]);
        const value = initial[edge] + delta * ((edge === 'left' || edge === 'top') !== Boolean(flip) ? 1 : -1);
        // Keep at least one DrawingML unit on each axis after rounding.
        const limit = Math.min(100000, 99999 - Math.round(initial[opposite] * 100000));
        draft.crop = { ...initial, [edge]: Math.max(extent[edge], Math.min(limit, Math.round(value * 100000)) / 100000) };
    }

    function previewCrop({ layer, crop, extent }) {
        const frame = layer.querySelector('.picture-crop-window');
        for (const handle of frame.children) {
            const edge = handle.dataset.crop;
            const span = 1 - extent[edge] - extent[pictureEdges[edge]];
            frame.style[edge] = (crop[edge] - extent[edge]) * 100 / span + '%';
            handle.setAttribute('aria-label', `Crop ${edge}, ${Number((crop[edge] * 100).toFixed(3))}%`);
        }
        layoutPicture(picturePreview.querySelector('img'), crop);
    }

    function pictureKey(event) {
        if (event.isComposing || event.altKey || !pictureDraft) return;
        const { key, target } = event;
        const edge = target.dataset.crop;
        if (key === 'Escape' && !pictureDraft.saving) closePictureEdit(true);
        else if ((event.ctrlKey || event.metaKey) && key.toLowerCase() === 's' ||
            key === 'Enter' && !event.shiftKey && (edge || target === pictureAlt)) void applyPictureEdit();
        else if (edge && key.startsWith('Arrow') && pictureCurrent(pictureDraft) && !pictureDraft.drag) {
            const step = event.shiftKey ? .1 : .01;
            adjustCrop(pictureDraft, pictureDraft.crop, edge,
                key === 'ArrowLeft' ? -step : key === 'ArrowRight' ? step : 0,
                key === 'ArrowUp' ? -step : key === 'ArrowDown' ? step : 0);
            updatePictureTools();
            updateDraftWarning();
        } else {
            if (target === pictureAlt || key.startsWith('Arrow')) event.stopPropagation();
            return;
        }
        event.preventDefault();
        event.stopPropagation();
    }

    function transferPicture(event, transfer) {
        // A clipboard bitmap can be exposed only as a file item.
        const files = transfer.files?.length ? transfer.files :
            Array.from(transfer.items ?? []).filter(item => item.kind === 'file').map(item => item.getAsFile());
        if (!files.length && !transfer.types?.includes('Files')) return;
        event.preventDefault();
        if (!mayAuthor() || !deck.slides[index] || gesture || thumbnailDrag || window.CellBridgeMenu?.isOpen ||
            document.querySelector('dialog[open]')) return;
        if (files.length !== 1 || !files[0]) {
            showError('Insert one PNG or JPEG picture at a time. If the browser cannot read it, use Picture.', false);
            return;
        }
        const position = event.type === 'drop' ? slidePoint(event) : undefined;
        void insertImage(files[0], deck.slides[index], position);
    }

    async function insertImage(file, slide, position, replacement) {
        if (!file || !slide || !mayAuthor() || slide !== deck.slides[index]) return;
        if (replacement && (replacement.frame !== objectFrame || !pictureCurrent(replacement) || pictureDraft)) return;
        const reason = objectCommandBlocked();
        if (reason) return showError(reason, false);
        if (file.size === 0 || file.size >= 1.4 * 1024 * 1024 ||
            !(file.type ? /^(image\/png|image\/jpeg)$/.test(file.type) : /\.(png|jpe?g)$/i.test(file.name))) {
            showError('Choose a PNG or JPEG picture under 1.4 MiB.', false);
            return;
        }
        choosingImage = true;
        updateControls();
        let data;
        try {
            data = await new Promise((resolve, reject) => {
                const reader = new FileReader();
                reader.onload = () => resolve(reader.result.slice(reader.result.indexOf(',') + 1));
                reader.onerror = reader.onabort = reject;
                reader.readAsDataURL(file);
            });
        } catch {
            showError('The browser could not read this picture.', false);
        } finally {
            choosingImage = false;
            updateControls();
        }
        if (!data || slide !== deck?.slides[index]) return;
        if (!replacement) void runEdit({ kind: 'insertImage', data, ...position });
        else if (replacement.frame === objectFrame && pictureCurrent(replacement) && !pictureDraft)
            void runEdit({ kind: 'replaceImage', shape: replacement.shape.id, data });
    }

    function objectKey(event, key) {
        const { target } = event;
        if (!canvas.contains(target) || !target.matches('.selectable, .object-handle, td[data-row]')) return false;
        const focusedShape = target.matches('.selectable') && [...objects.keys()].find(shape => objects.get(shape) === target);
        if (key === ' ' && event.shiftKey && focusedShape) {
            toggleObject(focusedShape);
            return true;
        }
        if (key === 'escape') {
            selectObject(undefined);
            canvas.focus({ preventScroll: true });
            return true;
        }
        const vector = { arrowleft: [-1, 0], arrowright: [1, 0], arrowup: [0, -1], arrowdown: [0, 1] }[key];
        const step = event.shiftKey ? 10 : 1;
        if (focusedShape?.table?.textOnly && key === 'enter') selectObject(focusedShape);
        if (selectedObjects.length > 1) {
            if (vector && (!focusedShape || selectedObjects.includes(focusedShape))) {
                const [dx, dy] = vector;
                moveObjects(selectedObjects, selectedObjects.map(shape => transformBounds(shape, 'move', dx * step, dy * step)));
            }
            return Boolean(vector || key === 'enter' || key === 'delete');
        }
        if (focusedShape && canAddShapeText(focusedShape) && mayAuthor() &&
            (key === 'enter' || key === 'f2' || [...event.key].length === 1)) {
            beginShapeText(focusedShape, key === 'enter' || key === 'f2' ? '' : event.key);
            return true;
        }
        if (focusedShape && (vector || key === 'enter' || key === 'delete')) selectObject(focusedShape);
        if (!selectedShape) return false;
        const tableCell = target.matches('td[data-row]');
        if (tableCell && objects.get(selectedShape)?.contains(target)) {
            if (key === 'tab') {
                const next = adjacentCell(target, event.shiftKey);
                if (next) focusCell(next);
                return Boolean(next);
            }
            if (event.keyCode !== 229 && (key === 'enter' || key === 'f2' || [...event.key].length === 1)) {
                focusCell(target);
                openCellEditor(key === 'enter' || key === 'f2' ? undefined : event.key);
                return true;
            }
        }
        if (key === 'enter' && target.matches('.selectable')) {
            if (pictureAvailable(selectedShape)) {
                const button = pictureDraft?.shape !== selectedShape ? byId('picture-resume') :
                    pictureDraft.layer?.querySelector('button') ?? pictureAlt;
                (pictureDraft ? button : byId('replace-image')).focus();
                return true;
            }
            if (canStyleLine(selectedShape)) {
                openLineStyleEditor(selectedShape);
                return true;
            }
            if (selectedShape.chart) {
                target.querySelector('.slide-chart-data').click();
                return true;
            }
            const cell = activeCell && target.querySelector(`[data-row="${activeCell.row}"][data-column="${activeCell.column}"]`);
            (cell ?? target.querySelector('textarea') ?? target).focus({ preventScroll: true });
            return true;
        }
        if (key === 'delete' && !tableCell) {
            if (!event.repeat && mayAuthor()) objectAction('deleteObject');
            return true;
        }
        if (!vector) return false;
        const [dx, dy] = vector;
        if (tableCell && activeCell) {
            const row = activeCell.row + (dy > 0 ? activeCell.rowSpan : dy);
            const column = activeCell.column + (dx > 0 ? activeCell.colSpan : dx);
            selectCell(row, column, event.shiftKey);
            objects.get(selectedShape).querySelector(`[data-row="${activeCell.row}"][data-column="${activeCell.column}"]`)?.focus({ preventScroll: true });
        } else if (mayAuthor()) {
            const edge = target.dataset.handle ?? 'move';
            if (edge === 'rotate') turnObject(selectedShape, (dx || dy) * (event.shiftKey ? 15 : 1));
            else if (canTransform(selectedShape, edge))
                transformObject(selectedShape, transformBounds(selectedShape, edge, dx * step, dy * step));
        }
        return true;
    }

    if (typeof ResizeObserver === 'function') new ResizeObserver(revealThumbnail).observe(rail);

    window.addEventListener('pagehide', () => {
        pageAway = true;
        thumbnailObserver?.disconnect();
        thumbnailObserver?.takeRecords();
    });
    window.addEventListener('pageshow', () => {
        if (!pageAway) return;
        pageAway = false;
        if (!thumbnailObserver) return;
        for (const button of thumbnails.keys()) thumbnailObserver.observe(button);
    });
    document.addEventListener('fullscreenchange', () => {
        if (presenting && !document.fullscreenElement) exitPresentation();
    });
    canvas.addEventListener('focus', () => selectParagraph(undefined));
    canvas.addEventListener('click', event => {
        // Inserting the handles on focus can change the eventual click target.
        if (event.target === canvas && event.detail > 0 && !pointerDownOnCanvas) return;
        if (event.target === canvas || event.target.matches('p')) selectParagraph(undefined);
        const outsideObject = selectedObjects.length > 1 && !event.target.closest('.selectable, .object-handle') &&
            !event.shiftKey && !event.ctrlKey && !event.metaKey;
        if ((event.target === canvas || outsideObject) && !authoring && !gesture) selectObject(undefined);
    });
    canvas.addEventListener('pointerdown', event => { pointerDownOnCanvas = event.target === canvas; });
    canvas.addEventListener('pointermove', moveGesture);
    for (const type of ['pointerup', 'pointercancel', 'lostpointercapture']) canvas.addEventListener(type, finishGesture);
    formatTools.addEventListener('mousedown', event => {
        if (event.button === 0 && document.activeElement === fields.get(activeParagraph) &&
            event.target.closest('button, #text-color')) event.preventDefault();
    });
    for (const button of marks) {
        button.addEventListener('click', () => applyFormat(button.id, !selectedTextFormat()?.[button.id]));
    }
    for (const button of alignments) {
        button.addEventListener('click', () => {
            if (!textTools.hidden) textToolsButton.click();
            applyFormat('align', button.dataset.align);
        });
    }
    addTextButton.addEventListener('click', () => beginShapeText(selectedShape));
    function commitTextLayout(control) {
        if (control.disabled || !mayAuthor() || !control.reportValidity()) return;
        const key = control.dataset.box;
        const shape = selectedShape;
        const numeric = control.type === 'number';
        const value = numeric ? control.valueAsNumber : key === 'wrap' ? control.getAttribute('aria-pressed') !== 'true' : control.value;
        if (control === spacingInput) {
            if (!textTools.hidden) textToolsButton.click();
            applyFormat('characterSpacing', Math.round(value * 100) / 100);
        } else if (shape?.canEditTextBox === true && shape.textBox && value !== textBoxValue(shape.textBox, key)) {
            if (!textTools.hidden) textToolsButton.click();
            (fields.get(activeParagraph) ?? objects.get(shape)).focus({ preventScroll: true });
            void runEdit({ kind: 'textBox', shape: shape.id, textBox: { [key]: value } });
        }
    }
    for (const control of [spacingInput, ...boxControls]) {
        control.addEventListener(control.type === 'button' ? 'click' : 'change', () => commitTextLayout(control));
        if (control.type !== 'number') continue;
        if (control !== spacingInput) {
            control.min = -2147483648 / emuPerPoint;
            control.max = 2147483647 / emuPerPoint;
        }
        control.addEventListener('input', updateDraftWarning);
        control.addEventListener('blur', () => {
            updateTextTools();
            updateDraftWarning();
        });
        control.addEventListener('keydown', event => {
            if (event.isComposing || event.key !== 'Enter' && event.key !== 'Escape') return;
            event.preventDefault();
            if (event.key === 'Enter') commitTextLayout(control);
            else {
                control.value = control.defaultValue;
                textToolsButton.click();
            }
        });
    }
    for (const button of lists) {
        button.addEventListener('click', () =>
            applyFormat('list', activeParagraph?.format.list === button.dataset.list ? 'none' : button.dataset.list));
    }
    fontInput.addEventListener('change', () => applyFormat('fontFamily', fontInput.value));
    colorInput.addEventListener('change', () => applyFormat('color', colorInput.value.toUpperCase()));
    function commitSize(restoreFocus) {
        const size = sizeInput.valueAsNumber;
        // A table command can start only once the size draft has been consumed.
        if (activeCell) showSize();
        if (editableSize(size)) applyFormat('fontSize', Math.round(size * 100) / 100, restoreFocus);
        if (!activeCell) showSize();
    }
    sizeInput.addEventListener('change', () => commitSize(document.activeElement === sizeInput));
    sizeInput.addEventListener('input', updateDraftWarning);
    sizeInput.addEventListener('blur', updateDraftWarning);
    sizeInput.addEventListener('keydown', event => {
        if (event.key === 'Enter') commitSize(true);
        else if (event.key === 'Escape') {
            showSize();
            (fields.get(activeParagraph) ?? selectedCellElement())?.focus({ preventScroll: true });
        } else return;
        event.preventDefault();
    });
    presentButton.addEventListener('click', present);
    byId('exit').addEventListener('click', exitPresentation);
    newSlideButton.addEventListener('click', () => insertSlide());
    bindToolbarMenuTrigger(layoutButton, event => showSlideLayouts(layoutButton, event));
    bindToolbarMenuTrigger(changeLayoutButton, event => showSlideLayouts(changeLayoutButton, event, true));
    duplicateSlideButton.addEventListener('click', () => slideAction('slideDuplicate'));
    duplicateObjectButton.addEventListener('click', () => duplicateObject(selectedShape));
    deleteSlideButton.addEventListener('click', () => slideAction('slideDelete'));
    bindToolbarMenu(slideActions, 'slide-actions-menu', () => {
        const slide = deck.slides[index];
        const onSlide = run => () => { if (deck.slides[index] === slide && mayAuthor()) run(); };
        return [...['append', 'earlier', 'later'].map(kind => slideMenuItem(kind)), null, ...slideContentMenuItems(onSlide)];
    });
    rail.addEventListener('contextmenu', showThumbnailMenu);
    rail.addEventListener('dblclick', event => {
        if (event.target.closest('.thumbnail-section')) renameSection(event.target.closest('.thumbnail'));
    });
    rail.addEventListener('keydown', event => {
        if (isContextMenuKey(event)) showThumbnailMenu(event);
        else if (event.key === 'F2' && !event.repeat && !event.isComposing && !event.defaultPrevented &&
            !event.ctrlKey && !event.metaKey && !event.altKey && !event.shiftKey &&
            canRenameSection(thumbnails.get(event.target)?.slide)) {
            event.preventDefault();
            renameSection(event.target);
        }
    });
    canvas.addEventListener('contextmenu', showObjectMenu);
    canvas.addEventListener('keydown', event => {
        if (isContextMenuKey(event)) showObjectMenu(event);
    });
    document.addEventListener('copy', clipboardCopy);
    document.addEventListener('paste', clipboardPaste);
    canvas.addEventListener('dragover', event => {
        if (event.defaultPrevented || !event.dataTransfer?.types.includes('Files')) return;
        event.preventDefault();
        event.dataTransfer.dropEffect = mayAuthor() ? 'copy' : 'none';
    });
    canvas.addEventListener('drop', event => {
        if (!event.defaultPrevented && event.dataTransfer) transferPicture(event, event.dataTransfer);
    });
    document.addEventListener('cut', event => {
        if (!event.defaultPrevented && copiedObject) {
            copiedObject = undefined;
            objectMessage('');
        }
    });
    for (const button of paintButtons) {
        const kind = button.dataset.slidePaint;
        button.setAttribute('aria-expanded', 'false');
        button.addEventListener('click', () =>
            openPaintTools(kind, kind === 'background' ? undefined : selectedShape, button));
    }
    paintPalette.addEventListener('input', updateDraftWarning);
    byId('slide-fill-solid').addEventListener('click', () => showGradient(false));
    byId('slide-fill-gradient').addEventListener('click', () => showGradient(true));
    gradientStop.addEventListener('change', () => selectGradientStop(gradientStop.selectedIndex));
    gradientForm.addEventListener('input', event => {
        if (event.target !== gradientStop) updateGradient();
    });
    gradientAdd.addEventListener('click', addGradientStop);
    gradientRemove.addEventListener('click', () => {
        const { stops } = paintEdit.gradient;
        const i = gradientStop.selectedIndex;
        stops.splice(i, 1);
        selectGradientStop(Math.min(i, stops.length - 1));
        gradientStop.focus();
    });
    gradientForm.addEventListener('submit', event => {
        event.preventDefault();
        if (gradientForm.hidden || !paintEdit?.gradient) return;
        updateGradient();
        if (gradientForm.checkValidity()) applyPaint(undefined, paintEdit.gradient);
    });
    byId('gradient-cancel').addEventListener('click', () => closePaintTools(true));
    paintReset.addEventListener('click', () => applyPaint('none'));
    byId('slide-paint-close').addEventListener('click', () => closePaintTools(true));
    paintTools.addEventListener('close', () => {
        if (paintTools.open || !paintEdit) return;
        const { anchor } = paintEdit;
        if (anchor.matches('[data-slide-paint]')) anchor.setAttribute('aria-expanded', 'false');
        clearGradientPreview();
        paintEdit = undefined;
        updateDraftWarning();
        if (!window.CellBridgePanel.redirected(paintTools)) anchor.focus({ preventScroll: true });
    });
    rail.addEventListener('dragstart', event => {
        const button = event.target.closest('.thumbnail');
        if (!button?.draggable || !mayMoveSlide()) {
            event.preventDefault();
            return;
        }
        thumbnailDrag = button;
        thumbnailDrag.dataset.dragging = '';
        event.dataTransfer.effectAllowed = 'move';
        event.dataTransfer.setData('text/plain', button.querySelector('.thumbnail-number').textContent.trim());
    });
    rail.addEventListener('dragover', event => {
        const button = event.target.closest('.thumbnail');
        clearThumbnailDrop();
        if (!thumbnailDrag || !button || !mayMoveSlide()) return;
        const { source, target, after } = thumbnailDestination(event, button);
        if (source === target) return;
        event.preventDefault();
        event.dataTransfer.dropEffect = 'move';
        thumbnailDrop = button;
        button.dataset.drop = after ? 'after' : 'before';
    });
    rail.addEventListener('dragleave', event => {
        if (!rail.contains(event.relatedTarget)) clearThumbnailDrop();
    });
    rail.addEventListener('drop', event => {
        const button = event.target.closest('.thumbnail');
        if (!thumbnailDrag || !button || !mayMoveSlide()) return;
        event.preventDefault();
        const { source, target } = thumbnailDestination(event, button);
        clearThumbnailDrag();
        moveSlide(source, target);
    });
    rail.addEventListener('dragend', clearThumbnailDrag);
    bindToolbarMenu(objectActions, 'slide-arrange-menu', () => {
        const shape = selectedShape;
        const onObject = run => (...args) => { if (selectedShape === shape && mayAuthor()) run(...args); };
        return objectMenuItems(shape, onObject);
    });
    bindToolbarMenu(alignObjects, 'slide-align-menu', alignMenuItems);
    byId('insert-text-box').addEventListener('click', () => { void insertTextBox(); });
    byId('shape-type').addEventListener('change', () => {
        if (authoringDraft?.dialog === shapeDialog) updateAuthoringDialog();
    });
    const openShapeDialog = bindAuthoringDialog(shapeDialog, () => {
        const type = byId('shape-type').value;
        const text = byId('shape-text').value;
        return { kind: 'insertShape', type, ...(text && { text }),
            ...(type !== 'textBox' && { color: byId('shape-fill').value.toUpperCase() }) };
    });
    bindToolbarMenu(byId('insert-shape'), 'slide-shape-menu', shapeMenuItems, 2);
    bindToolbarMenu(drawButton, 'slide-draw-menu', () => shapeMenuItems(true), 2);
    const openTableDialog = bindAuthoringDialog(tableDialog, () => {
        const rows = byId('table-rows').valueAsNumber, columns = byId('table-columns').valueAsNumber;
        return rows * columns <= 2500 ? { kind: 'tableInsert', rows, columns } :
            'Use up to 100 rows and columns and 2,500 cells per table.';
    });
    for (const field of [lineFields.head, lineFields.tail]) {
        for (const type of ['none', 'triangle', 'stealth', 'diamond', 'oval', 'arrow'])
            field.add(new Option(type[0].toUpperCase() + type.slice(1), type));
    }
    const openLineStyleDialog = bindAuthoringDialog(lineStyleDialog, lineStyleEdit);
    lineStyleButton.addEventListener('click', () => openLineStyleEditor(selectedShape, lineStyleButton));
    lineStyleDialog.addEventListener('input', () => previewLineStyle(authoringDraft.shape));
    const openObjectBoundsDialog = bindAuthoringDialog(objectBoundsDialog, objectBoundsEdit);
    const openLinkDialog = bindAuthoringDialog(linkDialog, linkEdit);
    document.addEventListener('editorcommandschemechange', updateLinkShortcut);
    updateLinkShortcut();
    linkButton.addEventListener('click', () => openLinkEditor(fields.get(activeParagraph) ?? linkButton));
    linkUrl.addEventListener('input', () => {
        byId('slide-link-actions').hidden = linkUrl.value !== openLink.getAttribute('href');
        linkDialog.querySelector('.dialog-error').textContent = '';
    });
    byId('insert-table').addEventListener('click', event => openTableDialog(event.currentTarget));
    byId('insert-image').addEventListener('click', () => {
        pickedImage = { slide: deck.slides[index] };
        byId('image-file').click();
    });
    byId('image-file').addEventListener('cancel', () => { pickedImage = undefined; });
    byId('image-file').addEventListener('change', event => {
        const [file] = event.target.files;
        event.target.value = '';
        const target = pickedImage;
        pickedImage = undefined;
        if (target) void insertImage(file, target.slide, undefined, target.replacement);
    });
    for (const button of byId('picture-actions').querySelectorAll('button'))
        button.addEventListener('click', () => beginPictureEdit(button.id, selectedShape));
    pictureTools.addEventListener('keydown', pictureKey);
    pictureAlt.addEventListener('input', () => {
        updatePictureTools();
        updateDraftWarning();
    });
    byId('picture-reset').addEventListener('click', () => {
        if (!pictureDraft?.crop || !pictureCurrent(pictureDraft)) return;
        pictureDraft.crop = { ...noCrop };
        updatePictureTools();
        updateDraftWarning();
    });
    byId('picture-cancel').addEventListener('click', () => closePictureEdit(true));
    byId('picture-apply').addEventListener('click', applyPictureEdit);
    byId('picture-resume').addEventListener('click', () => {
        const draft = pictureDraft;
        if (!draft || draft.version !== version || deck.slides[draft.number] !== draft.slide || !mayAuthor()) return;
        if (index !== draft.number) selectSlide(draft.number);
        selectObject(draft.shape);
        (draft.layer?.querySelector('button') ?? pictureAlt).focus({ preventScroll: true });
    });
    stage.addEventListener('scroll', positionPictureTools, { passive: true });
    window.addEventListener('resize', positionPictureTools);
    if (typeof ResizeObserver === 'function') {
        const observer = new ResizeObserver(positionPictureTools);
        for (const node of [stage, canvas, pictureTools]) observer.observe(node);
    }
    tableEditCell.addEventListener('click', () => openCellEditor());
    separateTableButton.addEventListener('click', separateTableObjects);
    chartField.addEventListener('keydown', event => {
        if (event.isComposing || chartDraft?.composing || event.keyCode === 229 ||
            event.altKey || event.ctrlKey || event.metaKey || !['Enter', 'Tab'].includes(event.key)) return;
        if (!chartDraft || chartField.readOnly && !chartDraft.saving) return;
        event.preventDefault();
        if (chartDraft.saving) return;
        if (event.key === 'Enter') {
            void applyChartEdit();
            return;
        }
        const cells = [...chartTable.querySelectorAll('.chart-label-edit, .chart-point-edit')];
        const next = cells[cells.indexOf(chartDraft.button) + (event.shiftKey ? -1 : 1)];
        void applyChartEdit(next ?? (event.shiftKey ? chartTable.parentElement : chartClose));
    });
    chartField.addEventListener('compositionstart', () => { chartDraft.composing = true; });
    chartField.addEventListener('compositionend', () => {
        const draft = chartDraft;
        if (!draft) return;
        draft.composing = false;
        if (document.activeElement !== chartField) queueMicrotask(() => {
            if (chartDraft === draft) void applyChartEdit(null);
        });
    });
    chartField.addEventListener('blur', event => {
        const target = event.relatedTarget;
        if (!chartDialog.open || !chartDraft || target === chartCancel ||
            target?.closest?.('[aria-controls="editor-recovery"], #editor-recovery')) return;
        void applyChartEdit(target?.closest?.('#chart-values button') ?? null);
    });
    chartDialog.addEventListener('mousedown', event => {
        // Keep focus until the click, including in browsers that don't focus buttons on press.
        if (document.activeElement === chartField &&
            event.target.closest('#chart-values button, #chart-point-cancel, [aria-controls="editor-recovery"]'))
            event.preventDefault();
    });
    chartDialog.querySelector('form').addEventListener('submit', event => {
        event.preventDefault();
        if (chartDraft) void applyChartEdit();
        else chartDialog.close();
    });
    chartDialog.querySelector('form').addEventListener('input', () => {
        chartField.removeAttribute('aria-invalid');
        if (chartDraft?.percent)
            chartField.parentElement.toggleAttribute('data-percent', !chartField.value.trimEnd().endsWith('%'));
        updateDraftWarning();
        if (!chartDraft?.saving && mayAuthor()) chartMessage('');
    });
    chartClose.addEventListener('click', () => chartDialog.close());
    chartCancel.addEventListener('click', () => finishChartEdit());
    chartDialog.addEventListener('cancel', event => {
        if (!chartDraft || window.CellBridgePanel.redirected(chartDialog)) return;
        event.preventDefault();
        if (!chartDraft.saving) finishChartEdit();
    });
    chartDialog.addEventListener('close', () => {
        if (chartDialog.open) return;
        if (!window.CellBridgePanel.redirected(chartDialog)) chartView?.trigger?.focus({ preventScroll: true });
        chartView = chartDraft = undefined;
        chartField.remove();
        updateDraftWarning();
    });
    for (const button of tableCommands) {
        button.addEventListener('click', () => { if (!button.disabled) tableAction(button.dataset.tableCommand); });
    }
    for (const [id, kind, property, coordinate] of [
        ['table-height', 'tableRowHeight', 'height', 'row'],
        ['table-width', 'tableColumnWidth', 'width', 'column'],
        ['table-fill', 'tableFill', 'color'],
        ['table-border', 'tableBorder', 'color'],
    ]) {
        const input = byId(id);
        input.addEventListener('change', () => {
            if (input.disabled || !mayEditTableLayout() || !input.reportValidity()) return;
            if (coordinate) {
                if (tableSizeDraft?.input === input) tableSizeDraft = undefined;
                updateDraftWarning();
                if (input.valueAsNumber === tableSizeValue(input)) return;
            }
            const { row, column } = activeCell;
            void runEdit(tableEdit(kind, coordinate ? {
                [coordinate]: coordinate === 'row' ? row : column, [property]: input.valueAsNumber,
            } : { row, column, color: input.value.toUpperCase() }));
        });
        if (!coordinate) continue;
        input.addEventListener('input', () => {
            if (input.disabled || !mayEditTableLayout()) return;
            const { row, column } = activeCell;
            tableSizeDraft = input.valueAsNumber === tableSizeValue(input) ? undefined :
                { input, slide: deck.slides[index], shape: selectedShape, row, column };
            updateDraftWarning();
        });
        function discardSize() {
            if (tableSizeDraft?.input !== input) return;
            tableSizeDraft = undefined;
            updateTableControls();
        }
        input.addEventListener('blur', () => { if (mayAuthor()) discardSize(); });
        input.addEventListener('keydown', event => {
            if (event.key !== 'Escape' || tableSizeDraft?.input !== input) return;
            event.preventDefault();
            discardSize();
        });
    }
    byId('undo').addEventListener('click', () => moveHistory(false));
    byId('redo').addEventListener('click', () => moveHistory(true));
    byId('save').addEventListener('click', () => {
        if (cellDraftDirty()) void commitCellEditor(cellDraft, true);
        else if (canSavePictureDraft()) void applyPictureEdit();
        else void session.flush({ explicit: true });
    });
    byId('retry').addEventListener('click', () => deck ? session.flush() : load());
    notesToggle.addEventListener('click', toggleNotes);
    notesPane.addEventListener('input', event => { if (event.target === notesText) trackNotes(); });
    notesPane.addEventListener('compositionstart', event => {
        if (event.target === notesText) notesCompositionSlide = notesFieldSlide;
    });
    document.addEventListener('compositionend', event => {
        if (event.target.id !== 'notes-text') return;
        if (event.target === notesText) trackNotes();
        notesCompositionSlide = undefined;
    });
    notesPane.addEventListener('keydown', event => {
        if (event.target !== notesText) return;
        event.stopPropagation();
        if (event.isComposing || event.altKey) return;
        if (event.key === 'Escape') toggleNotes();
        else if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 's') session.flush({ explicit: true });
        else if ((event.ctrlKey || event.metaKey) && !notesDrafts.size && !savingNotes && /^[zy]$/i.test(event.key)) {
            moveHistory(event.key.toLowerCase() === 'y' || event.shiftKey);
        } else return;
        event.preventDefault();
    });
    byId('previous').addEventListener('click', () => selectSlide(index - 1));
    byId('next').addEventListener('click', () => selectSlide(index + 1));
    byId('zoom').addEventListener('change', event => document.body.style.setProperty('--zoom', event.target.value));
    findButton.addEventListener('click', openFind);
    findText.addEventListener('input', event => { if (!event.isComposing) refreshFind(true); });
    findText.addEventListener('compositionend', () => refreshFind(true));
    findPrevious.addEventListener('click', () => moveFind(-1));
    findNext.addEventListener('click', () => moveFind(1));
    byId('find-close').addEventListener('click', () => closeFind());
    for (const type of ['keydown', 'keyup']) document.addEventListener(type, event => {
        if (gesture?.last && event.key === (gesture.angle ? 'Shift' : 'Alt'))
            moveGesture({ ...gesture.last, altKey: event.altKey, shiftKey: event.shiftKey });
    });
    document.addEventListener('keydown', event => {
        const { target } = event;
        if (!deck || authoring || event.isComposing || event.altKey || event.defaultPrevented ||
            target.closest?.('dialog') || window.CellBridgeMenu?.isOpen) return;
        const key = event.key.toLowerCase();
        if (key === 'escape' && document.querySelector('.slide-dialog[open]')) return;
        if (event.ctrlKey || event.metaKey) {
            const thumbnail = target.closest?.('.thumbnail');
            const textControl = target.closest?.('input, textarea, select, [contenteditable]:not([contenteditable="false"])');
            if ((window.CellBridgeCommands?.isLinkShortcut?.(event) ?? (key === 'k' && !event.shiftKey && event.keyCode !== 229)) &&
                !linkButton.disabled && !composingField && notesCompositionSlide == null &&
                (focusedObjectTarget(target) || target === fields.get(activeParagraph))) {
                if (!event.repeat) openLinkEditor(textControl ?? objects.get(selectedShape));
            } else if (!event.shiftKey && !event.repeat && !composingField && !newSlideButton.disabled &&
                ((key === 'm' && (!textControl || canvas.contains(textControl))) || (key === 'd' && thumbnail))) {
                if (thumbnail && !thumbnail.hasAttribute('aria-current')) selectSlide([...rail.children].indexOf(thumbnail));
                if (key === 'm') void insertSlide();
                else slideAction('slideDuplicate');
            } else if (key === 'd' && !event.shiftKey && !presenting && !textControl && focusedObjectTarget(target)) {
                if (!event.repeat) duplicateObject(selectedShape);
            } else if (key === 'f' && !event.shiftKey && !presenting) openFind();
            else if (key === 's' && canSavePictureDraft()) void applyPictureEdit();
            else if (key === 's') session.flush({ explicit: true });
            else if (!event.shiftKey && (key === 'b' || key === 'i' || key === 'u') &&
                (target === fields.get(activeParagraph) || target === selectedCellElement() && !cellFormatReason())) {
                const mark = key === 'b' ? 'bold' : key === 'i' ? 'italic' : 'underline';
                applyFormat(mark, !selectedTextFormat()[mark]);
            } else if (event.target instanceof HTMLInputElement) return;
            else if (!presenting && (key === 'z' || key === 'y')) moveHistory(key === 'y' || event.shiftKey);
            else return;
        } else if (key === 'escape' && gesture) cancelGesture();
        else if (key === 'escape' && pictureDraft && !presenting) closePictureEdit(true);
        else if (key === 'escape' && !findBar.hidden) closeFind();
        else if (key === 'escape' && selectedObjects.length > 1) {
            selectObject(undefined);
            canvas.focus({ preventScroll: true });
        }
        else if (key === 'enter' && event.target === findText) moveFind(event.shiftKey ? -1 : 1);
        else if (event.target instanceof HTMLTextAreaElement) {
            if (key === 'escape') canvas.focus();
            else return;
        } else if (event.target instanceof HTMLSelectElement || event.target instanceof HTMLInputElement) return;
        else if (event.shiftKey && event.target.matches?.('.thumbnail') &&
            ['arrowup', 'arrowdown', 'arrowleft', 'arrowright'].includes(key)) {
            const source = [...rail.children].indexOf(event.target);
            moveSlide(source, source + (key === 'arrowup' || key === 'arrowleft' ? -1 : 1));
        }
        else if (!presenting && event.target.closest?.('.editor-toolbar') &&
            (key.startsWith('arrow') || ['home', 'end', 'pageup', 'pagedown'].includes(key))) return;
        else if (objectKey(event, key)) { /* The selected object handled the key. */ }
        else if (presenting && key === 'escape') exitPresentation();
        else if (['arrowleft', 'arrowup', 'pageup'].includes(key)) selectSlide(index - 1);
        else if (['arrowright', 'arrowdown', 'pagedown'].includes(key) ||
            (presenting && key === ' ' && !(event.target instanceof HTMLButtonElement))) selectSlide(index + 1);
        else if (key === 'home') selectSlide(0);
        else if (key === 'end') selectSlide(deck.slides.length - 1);
        else return;
        event.preventDefault();
    });

    void load();
})();
