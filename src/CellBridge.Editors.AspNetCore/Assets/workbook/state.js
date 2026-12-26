// The page hosts one workbook. Keep the saved snapshot separate from local
// edits and the snapshot currently in flight. Saves can finish during an edit.
export const model = {
    workbook: undefined,
    sheet: undefined,
    client: undefined,
    peerRefreshPending: false,
    loadFailed: false
};

export const edits = {
    pending: new Map(),
    dimensions: new Map(),
    calculation: undefined
};
export const pendingSorts = new Set();
export const undo = [];
export const redo = [];

const historyLimit = 200;

export function recordHistory(transaction) {
    // Undo and Redo transfer entries between stacks. Only a new edit adds one.
    redo.length = 0;
    undo.push(transaction);
    if (undo.length > historyLimit) undo.shift();
}

export const submission = {
    changes: undefined,
    dimensions: undefined,
    sorts: undefined,
    validationChanges: undefined,
    automatic: false,
    error: '',
    conflictRequiresReload: false,
    notice: ''
};

export const recovery = {
    sheets: undefined,
    uncertainCells: undefined,
    command: undefined
};

export const authoring = {
    sortTarget: undefined,
    sheetNameTarget: undefined,
    target: undefined,
    applying: false,
    posting: false,
    stale: false
};

const origin = { row: 0, column: 0 };
export const cursor = {
    active: origin,
    end: origin,
    extending: false,
    selectedChart: undefined,
    filterView: undefined
};

export const inputState = {
    edit: undefined,
    referenceDrag: undefined,
    referenceClick: false,
    openingReferencePicker: false,
    leaveGrid: false
};

export const gesture = {
    dragging: false,
    fillDrag: undefined,
    pressedLink: undefined,
    chartDrag: undefined,
    axisResize: undefined
};

export const transfer = { copiedRange: undefined, pasteTextTarget: undefined };
