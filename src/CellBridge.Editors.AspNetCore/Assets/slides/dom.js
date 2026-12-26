export const byId = id => document.getElementById(id);
export const canvas = byId('canvas');
export const workspace = canvas.closest('.workspace');
export const stage = canvas.parentElement;
export const rail = byId('thumbnails');

export const notesToggle = byId('notes-toggle');
export const notesPane = byId('notes-pane');
export const notesField = {
    element: byId('notes-text'),
    slide: undefined,
    baseline: undefined,
    compositionSlide: undefined,
};

export const formatTools = byId('paragraph-tools');
export const fontTools = byId('font-tools');
export const isFormatControl = node => fontTools.contains(node) || formatTools.contains(node);
export const textToolsButton = byId('text-tools-button');
export const textTools = byId('text-tools');
export const addTextButton = byId('add-shape-text');
export const spacingInput = byId('character-spacing');
export const boxControls = textTools.querySelectorAll('[data-box]');
export const fontInput = byId('font-family');
export const sizeInput = byId('font-size');
export const colorInput = byId('text-color');
export const findButton = byId('find');
export const findBar = byId('find-bar');
export const findText = byId('find-text');

export const mixedHint = byId('format-mixed');
export const formatReason = byId('format-unavailable');
export const newSlideButton = byId('new-slide');
export const layoutButton = byId('new-slide-layout');
export const changeLayoutButton = byId('change-slide-layout');
export const shapeButton = byId('insert-shape');
export const linkButton = byId('slide-link');

export const slideActions = byId('slide-actions');
export const duplicateSlideButton = byId('duplicate-slide');
export const presentButton = byId('present');
export const objectActions = byId('object-actions');
export const duplicateObjectButton = byId('duplicate-object');
export const objectSelectionCount = byId('object-selection-count');

export const pictureAlt = byId('picture-alt-text');

export const paintTools = byId('slide-paint-tools');
export const paintButtons = document.querySelectorAll('[data-slide-paint]');
export const gradientForm = byId('slide-gradient');

export const alignObjects = byId('align-objects');
export const tableToolsButton = byId('table-tools-button');
export const tableTools = byId('table-tools');
export const tableEditCell = byId('table-edit-cell');
export const tableHeight = byId('table-height');
export const tableWidth = byId('table-width');

export const chartPane = byId('chart-pane');
export const chartField = document.createElement('input');
chartField.id = 'chart-point-value';
chartField.autocomplete = 'off';
chartField.setAttribute('aria-describedby', 'chart-data-status chart-point-status');

export const seriesFields = {
    color: byId('chart-series-color'), dashed: byId('chart-series-dashed'), markers: byId('chart-series-markers'),
};

export const lineStyleButton = byId('line-style');

mixedHint.title = 'Formatting applies to the whole paragraph. After a mixed property is changed and saved, Undo cannot restore its original values.';
export const marks = ['bold', 'italic', 'underline', 'strike'].map(byId);
export const lists = [...formatTools.querySelectorAll('[data-list]')];
export const alignments = [...formatTools.querySelectorAll('[data-align]'), ...textTools.querySelectorAll('[data-align]')];

// Rendering and revision updates share the same nodes to preserve focus and selection.
export const thumbnails = new Map();
export const previews = new WeakMap();
export const fields = new Map();
export const findLines = new Map();
export const objects = new Map();
