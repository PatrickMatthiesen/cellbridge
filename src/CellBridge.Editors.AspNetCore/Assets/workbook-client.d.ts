interface WorkbookBorderSide {
    style: 'none' | 'thin' | 'medium' | 'thick' | 'hair' | 'double' | 'dotted' | 'dashed' | 'dashDot' | 'dashDotDot' |
        'mediumDashed' | 'mediumDashDot' | 'mediumDashDotDot' | 'slantDashDot';
    /** Optional #RRGGBB stroke color. */
    color?: string;
    /** Keep both source fields when copying or restoring a native color. Omit both for new strokes. */
    sourceId?: number;
    sourceFingerprint?: string;
}

type WorkbookBorderAppearance = WorkbookBorderSide | { style: 'unsupported' };

interface WorkbookFormat {
    bold?: boolean;
    italic?: boolean;
    color?: string;
    /** A solid color in #RRGGBB, 'none', or 'unsupported' with its fill ID and fingerprint. */
    fill?: string;
    /** Workbook fill index. Required with fillFingerprint when fill is 'unsupported'. */
    fillId?: number;
    /** SHA-256 fingerprint as 64 lowercase hexadecimal characters. Required with fillId when fill is 'unsupported'. */
    fillFingerprint?: string;
    numberFormat?: 'general' | 'number' | 'percent' | 'currency' | 'date' | 'custom';
    /** Fractional digits from 0 to 15 for number, percent or currency. Defaults to 2. */
    decimals?: number;
    /** Use a thousands separator with number or percent when creating a format. */
    grouped?: boolean;
    /** Currency code for the currency preset. Defaults to USD. */
    currency?: 'USD' | 'EUR' | 'GBP' | 'DKK' | 'SEK' | 'NOK' | 'JPY' | 'CAD' | 'AUD' | 'CHF' | 'INR' | 'CNY';
    /** Workbook number format ID for a supported preset or an exact custom code match. */
    numberFormatId?: number;
    /** Required with custom. Use the exact supported code, up to 64 UTF-16 code units. */
    numberCode?: string;
    /** Integer from 0 to 250. */
    indent?: number;
    /** Omit unchanged edges and send { style: 'none' } to clear an edge. */
    borderTop?: WorkbookBorderSide;
    borderRight?: WorkbookBorderSide;
    borderBottom?: WorkbookBorderSide;
    borderLeft?: WorkbookBorderSide;
    underline?: boolean;
    strike?: boolean;
    wrap?: boolean;
    horizontal?: 'general' | 'left' | 'center' | 'right' | 'justify';
    vertical?: 'top' | 'center' | 'bottom';
    /** A plain font name, or an empty string to reset it to the inherited font. */
    fontName?: string;
    /** Point size from 1 to 409, or zero to reset it to the inherited size. */
    fontSize?: number;
}

interface WorkbookCell {
    address: string;
    value: string;
    formula: string | null;
    readOnly: boolean;
    calculated: boolean;
    /** Excel cell type before display formatting or formula calculation. */
    rawType?: string | null;
    /** Value type after formula calculation, when available. */
    resultType?: 'number' | 'text' | 'boolean' | 'error' | 'blank' | 'date' | null;
    fixedImportedResult?: true;
    /** Inline format or a zero-based index into the worksheet's cellFormats. */
    format?: WorkbookFormat | number | null;
    appearanceId?: number;
}

/** Inclusive, 1-based bounds for read-only addresses without a WorkbookCell entry. */
interface WorkbookReadOnlyRange {
    startRow: number;
    startColumn: number;
    endRow: number;
    endColumn: number;
}

interface WorkbookSheet {
    name: string;
    cells: WorkbookCell[];
    readOnly: boolean;
    readOnlyRanges: WorkbookReadOnlyRange[];
    /** Supported external HTTP(S) links keyed by cell address. */
    links?: Record<string, string>;
    /** Plain Excel notes keyed by cell address. */
    notes?: Record<string, string>;
    canEditNotes: boolean;
    date1904: boolean;
    /** Formats shared by multiple cells on this worksheet. */
    cellFormats?: WorkbookFormat[];
    /** Formats for missing cells, keyed by 1-based row and column numbers. A row format takes precedence. */
    rowFormats?: Record<string, WorkbookFormat>;
    columnFormats?: Record<string, WorkbookFormat>;
    layout?: WorkbookSheetLayout;
    /** Chart previews based on projected cells or saved chart data. */
    charts?: WorkbookChart[];
}

interface WorkbookChartSource {
    sheet: string;
    range: string;
}

interface WorkbookChart {
    /** Opaque identifier supplied for editable charts. */
    id?: string;
    categorySource?: WorkbookChartSource;
    start: WorkbookChartAnchor;
    end: WorkbookChartAnchor;
    kind: 'line' | 'bar' | 'column' | 'pie';
    title: string | null;
    labels: string[];
    series: {
        source?: WorkbookChartSource;
        name: string;
        values: (number | null)[];
        color: string | null;
        dashed: boolean;
        markers: boolean;
        dataFormat?: string;
        valueLabels?: {
            position: 'b' | 't' | 'outEnd';
            format?: string;
            excludedPoints?: number[];
        };
    }[];
    usesSavedData: boolean;
    categoriesBetweenTicks?: boolean;
    legend: boolean;
    reverseCategories: boolean;
    format: string | null;
    minimum: number | null;
    maximum: number | null;
    majorUnit: number | null;
    background: string | null;
    border: string | null;
    gridline: string | null;
    textColor: string | null;
}

/** Zero-based cell position and pixel offsets at 100% zoom. */
interface WorkbookChartAnchor {
    row: number;
    column: number;
    x: number;
    y: number;
}

interface WorkbookFilterCriteria {
    /** One-based column number in the worksheet. */
    column: number;
    /** Literal cell values. Select blanks separately. */
    values: string[];
    includeBlanks: boolean;
}

interface WorkbookSheetLayout {
    defaultRowHeight: number | null;
    defaultColumnWidth: number | null;
    showGridLines: boolean;
    /** Counts of leading rows and columns. Omitted when zero. */
    frozenRows?: number;
    frozenColumns?: number;
    /** Saved worksheet filter range. Its first row contains the filter arrows. */
    autoFilter?: WorkbookReadOnlyRange;
    canEditAutoFilter?: boolean;
    autoFilterCriteria?: WorkbookFilterCriteria[];
    canEditAutoFilterCriteria?: boolean;
    /** Workbook names for visible rectangular ranges on this sheet, in A1 notation. */
    namedRanges?: Record<string, string>;
    /** Navigable worksheet-scoped names defined on this sheet, in A1 notation. */
    localNamedRanges?: Record<string, string>;
    /** The sheet supports creating and editing literal data validation lists. */
    canEditDropdowns?: boolean;
    canEditValidations?: boolean;
    /** Row heights in points and column widths in Excel character units. Zero means hidden. */
    rowHeights: Record<string, number>;
    columnWidths: Record<string, number>;
    merges: WorkbookReadOnlyRange[];
    /** Present when validation rules exist. An empty array indicates rules outside the grid. */
    validations?: WorkbookInputValidation[];
    /** Table ranges where editable cells accept literal values only. */
    tableInputs?: WorkbookReadOnlyRange[];
    tables?: WorkbookTable[];
    internalLinks?: WorkbookInternalLink[];
    conditionalFormats?: WorkbookConditionalFormat[];
    defaultFormat: WorkbookFormat | null;
    appearances: Record<string, WorkbookCellAppearance>;
    rowAppearances: Record<string, number>;
    columnAppearances: Record<string, number>;
}

interface WorkbookTable {
    range: WorkbookReadOnlyRange;
    name: string;
    style: string | null;
    header: boolean;
    /** Addresses that can be renamed through the native table header command. */
    editableHeaders?: string[] | null;
    /** One-based worksheet column indexes with a table formula. */
    calculatedColumns?: number[];
    showRowStripes: boolean;
    themeColors?: { header: string; stripe: string; body?: string };
}

/** Smaller priorities are evaluated first. Only editable rules can be addressed by priority. */
type WorkbookConditionalFormat = {
    range: WorkbookReadOnlyRange;
    priority: number;
    editable?: true;
    stopIfTrue?: boolean;
} & ({
    color?: string;
    fill?: string;
    bold?: boolean;
    italic?: boolean;
    dataBar?: never;
    colorScale?: never;
} & ({
    text: string;
    comparison?: never;
} | {
    text?: never;
    comparison: WorkbookConditionalComparison;
}) | {
    text?: never;
    comparison?: never;
    colorScale?: never;
    dataBar: { color: string; minLength: number; maxLength: number };
} | {
    text?: never;
    comparison?: never;
    dataBar?: never;
    colorScale: {
        minimum: WorkbookConditionalColorStop<'min'>;
        maximum: WorkbookConditionalColorStop<'max'>;
        midpoint?: WorkbookConditionalColorStop<'percentile'>;
    };
});

type WorkbookConditionalComparison = {
    first: number;
} & ({
    operator: 'equal' | 'notEqual' | 'lessThan' | 'lessThanOrEqual' | 'greaterThan' | 'greaterThanOrEqual';
    second?: never;
} | {
    operator: 'between' | 'notBetween';
    second: number;
});

type WorkbookConditionalColorStop<Kind extends 'min' | 'max' | 'percentile'> = { color: string } & (
    { kind: 'num'; value: number } |
    (Kind extends 'percentile' ? { kind: Kind; value: number } : { kind: Kind; value?: never })
);

interface WorkbookInternalLink {
    address: string;
    targetSheet: string;
    targetAddress: string;
    /** The link destination can be edited without unlocking the cell contents. */
    editable?: true;
}

type WorkbookValidationOperator = WorkbookConditionalComparison['operator'];

type WorkbookValidationEdit = { allowBlank: boolean } & (
    { type: 'list'; choices: string[]; sourceName?: never } |
    { type: 'list'; sourceName: string; choices?: never } |
    { type: 'decimal' | 'whole'; formula1: string } & (
        { operator: 'between' | 'notBetween'; formula2: string } |
        { operator: Exclude<WorkbookValidationOperator, 'between' | 'notBetween'>; formula2?: never }
    )
);

interface WorkbookInputValidation {
    ranges: WorkbookReadOnlyRange[];
    type: 'decimal' | 'whole' | 'list';
    operator?: WorkbookValidationOperator | null;
    formula1?: string | null;
    formula2?: string | null;
    sourceName?: string | null;
    editable?: boolean;
    allowBlank: boolean;
    choices: string[] | null;
    literalList?: boolean;
    decimal?: boolean;
    minimum: number | null;
    maximum: number | null;
    prompt: string | null;
    error: string | null;
}

interface WorkbookCellAppearance {
    fontName: string | null;
    fontSize: number | null;
    underline: boolean;
    strike: boolean;
    horizontal: 'left' | 'right' | 'center' | 'justify' | null;
    vertical: 'top' | 'center' | 'bottom' | null;
    wrap: boolean;
    indent: number;
    top: string | null;
    right: string | null;
    bottom: string | null;
    left: string | null;
    numberCode: string | null;
    numberCodeEditable?: true;
    numberFormatId?: number;
    borderTop?: WorkbookBorderAppearance;
    borderRight?: WorkbookBorderAppearance;
    borderBottom?: WorkbookBorderAppearance;
    borderLeft?: WorkbookBorderAppearance;
}

interface WorkbookView {
    name: string;
    version: string;
    /** Proof of consecutive saves by this editor. Absent on initial and peer reads. */
    history?: string | null;
    historyReset?: boolean;
    /** The document write grant, independent of worksheet and cell protections. */
    canWrite: boolean;
    canEdit: boolean;
    sheets: WorkbookSheet[];
    csrfToken: string;
    /** Identifies the workbook generation and worksheet structure for conflict recovery. */
    mergeScope?: string | null;
    /** Identifies the workbook generation for editor presence. */
    presenceScope?: string | null;
    draftScope?: string;
}

interface WorkbookChange {
    sheet: string;
    address: string;
    value: string;
    /** Set for formula edits. Omit for literal text, including text beginning with '='. */
    formula?: boolean;
    /** Preserve a stored literal's type or numeric spelling when inference would change it. */
    literalType?: 'string' | 'number';
    /** A patch with the properties to update. Replace custom codes only when numberCodeEditable is true. */
    format?: WorkbookFormat;
    /** Send an empty value to preserve the cell's raw value and formula. */
    formatOnly?: true;
}

type WorkbookTableStyle = 'TableStyleMedium2' | 'TableStyleMedium4' | 'TableStyleMedium9' | 'TableStyleLight1';

type WorkbookEdit = { sheet: string; range: string } & (
    /** Use the first scrollable cell, or A1 to unfreeze. */
    { kind: 'freezePanes' } |
    /** Set the worksheet range or remove its exact saved range. */
    { kind: 'setAutoFilter' | 'removeAutoFilter' } |
    { kind: 'setAutoFilterCriteria'; filter: WorkbookFilterCriteria } |
    /** Omit filter to clear every column. For one column, send empty values and includeBlanks false. */
    { kind: 'clearAutoFilterCriteria'; filter?: WorkbookFilterCriteria } |
    { kind: 'setHyperlink'; name: string } |
    { kind: 'removeHyperlink' } |
    /** Use the worksheet name as displayed and a single A1 address. Use the anchor for merged cells. */
    { kind: 'setInternalLink'; link: { sheet: string; address: string } } |
    { kind: 'removeInternalLink' } |
    { kind: 'setNote'; name: string } |
    { kind: 'removeNote' } |
    /** Omit type for workbook scope. Removal requires the exact saved range. */
    { kind: 'defineName' | 'removeName'; name: string; type?: 'sheet' } |
    /** Rename or retarget on the same sheet, preserving the original scope. */
    { kind: 'editName'; name: string; previousName: string; previousRange: string; type?: 'sheet' } |
    /** List one option per line. Editing an existing list requires its exact range. */
    { kind: 'setDropdown'; name: string } |
    { kind: 'removeDropdown' } |
    /** Use the exact range of an existing rule to change or remove it. */
    { kind: 'setValidation'; validation: WorkbookValidationEdit } |
    { kind: 'removeValidation' } |
    { kind: 'showGridlines' | 'hideGridlines'; range: 'A1' } |
    { kind: 'insertRow' | 'deleteRow' | 'insertColumn' | 'deleteColumn' | 'merge' | 'split' |
        'resizeTable' | 'deleteTable' | 'clearRules' | 'toggleTableTotals' | 'clearTableColumnFormula' | 'deleteSheet' } |
    { kind: 'renameTable' | 'renameTableHeader' | 'setTableColumnFormula' | 'addSheet' | 'renameSheet' | 'duplicateSheet'; name: string } |
    { kind: 'moveSheet'; type: 'left' | 'right' } |
    { kind: 'rowHeight' | 'columnWidth'; size: number } |
    { kind: 'rowHeight' | 'columnWidth'; type: 'hide' | 'unhide' } |
    { kind: 'createTable'; name?: string; header?: boolean } |
    /** Omit type to change banding without replacing the existing table style. */
    { kind: 'styleTable'; type: WorkbookTableStyle; bandedRows?: boolean } |
    { kind: 'styleTable'; type?: never; bandedRows: boolean } |
    { kind: 'border'; color: string } |
    { kind: 'addChart'; type: WorkbookChart['kind']; name?: string } |
    /** Supply only changed fields. An empty title removes it. Series indexes are zero-based. */
    { kind: 'updateChart'; range: ''; chart: {
        id: string;
        title?: string;
        legend?: boolean;
        categorySource?: WorkbookChartSource;
        series?: { index: number; color?: string; source?: WorkbookChartSource }[];
    } } |
    /** Position uses the inclusive range occupied by the chart. The source data is unchanged. */
    ({ kind: 'deleteChart' | 'positionChart' } & ({ chart: { id: string } } | { name: string })) |
    /** Identify the original rule by priority. Omit unchanged settings and use '' to clear a color. */
    { kind: 'editRule'; rule: {
        id: number;
        priority?: number;
        stopIfTrue?: boolean;
        text?: string;
        comparison?: WorkbookConditionalComparison;
        color?: string;
        fill?: string;
        bold?: boolean;
        italic?: boolean;
        colorScale?: WorkbookConditionalFormat['colorScale'];
        dataBar?: WorkbookConditionalFormat['dataBar'];
    } } |
    { kind: 'removeRule'; range: ''; rule: { id: number } } |
    { kind: 'addRule'; type: 'colorScale' | 'dataBar' } |
    { kind: 'addRule'; type: 'comparison'; operator: 'greaterThan' | 'lessThan' | 'equal'; value: number; color: string }
);

type WorkbookDimension = { sheet: string; axis: 'row' | 'column'; index: number; size: number | null };
type WorkbookWriteRequest = { version: string; csrfToken: string; history?: string } &
    ({ changes: readonly WorkbookChange[]; isolateInvalidFormulas?: true; dimensions?: readonly WorkbookDimension[] } |
        { edit: WorkbookEdit } | { restore: string; history: string });

interface WorkbookClientError extends Error {
    /** HTTP status, 401 for a sign-in redirect, or 0 when a request could not be completed. */
    status: number;
}

interface WorkbookClient {
    read(signal?: AbortSignal): Promise<WorkbookView>;
    save(version: string, changes: readonly WorkbookChange[], csrfToken: string, history?: string,
        dimensions?: readonly WorkbookDimension[]): Promise<WorkbookView>;
    saveEdit(version: string, edit: WorkbookEdit, csrfToken: string, history?: string): Promise<WorkbookView>;
    restore(version: string, restore: string, csrfToken: string, history: string): Promise<WorkbookView>;
    preview(version: string, changes: readonly WorkbookChange[], csrfToken: string, signal?: AbortSignal): Promise<{
        version: string;
        sheets: { name: string; cells: { address: string; value: string; resultType: NonNullable<WorkbookCell['resultType']> }[];
            charts?: WorkbookChart[] | null; invalidFormulas?: string[] | null }[];
    }>;
}

declare var WorkbookClient: {
    prototype: WorkbookClient;
    /** Accepts a GUID in 8-4-4-4-12 format and an optional same-origin API URL. */
    new (id: string, apiUrl?: string): WorkbookClient;
};
