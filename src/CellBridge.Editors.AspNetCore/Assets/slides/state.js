// One presentation per page. Each controller imports only the state it shares with other tools.
export const model = {
    deck: undefined,
    version: undefined,
    // Only structural history entries provide a restore target. The latest token authorizes the chain.
    historyToken: undefined,
    peerRefreshPending: false,
    csrfToken: undefined,
    revisionImages: undefined,
    mergeScope: undefined,
    presenceScope: undefined,
    draftScope: undefined,
    canWrite: undefined,
    canEdit: false,
    index: 0,
    presenting: false,
};

export const saveState = {
    authoring: undefined,
    savingText: false,
    savingShapeText: undefined,
    savingNotes: undefined,
    savingMixedFormatBarrier: undefined,
    autosaved: false,
    failure: undefined,
    recoverySlides: undefined,
    recoveryAuthoring: undefined,
    uncertainChanges: undefined,
};

export const selection = {
    shape: undefined,
    objects: [],
    frame: undefined,
    cell: undefined,
    anchor: undefined,
    paragraph: undefined,
};

export const drafts = {
    chartView: undefined,
    chart: undefined,
    section: undefined,
    authoring: undefined,
    tableSize: undefined,
    picture: undefined,
    paint: undefined,
    cell: undefined,
    displayedSize: '',
};

export const interaction = {
    gesture: undefined,
    cancelDrawing: undefined,
    cornerDrag: undefined,
    tableDrag: undefined,
    thumbnailDrag: undefined,
    typing: undefined,
    composingField: undefined,
    choosingImage: false,
};

export const notesDrafts = new Map();
export const changed = new Set();

export const textDirty = () => changed.size > 0;
export const dirty = () => textDirty() || notesDrafts.size !== 0 || Boolean(saveState.authoring?.edit);
