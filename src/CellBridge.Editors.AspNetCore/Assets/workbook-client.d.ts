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
    /** Workbook number format ID for a supported preset other than General. */
    numberFormatId?: number;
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

interface WorkbookChart {
    start: WorkbookChartAnchor;
    end: WorkbookChartAnchor;
    kind: 'line' | 'bar' | 'column' | 'pie';
    title: string | null;
    labels: string[];
    series: { name: string; values: (number | null)[]; color: string | null; dashed: boolean; markers: boolean }[];
    usesSavedData: boolean;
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

interface WorkbookSheetLayout {
    defaultRowHeight: number | null;
    defaultColumnWidth: number | null;
    showGridLines: boolean;
    /** Row heights in points and column widths in Excel character units. Zero means hidden. */
    rowHeights: Record<string, number>;
    columnWidths: Record<string, number>;
    merges: WorkbookReadOnlyRange[];
    validatedInputsOnly?: boolean;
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
    showRowStripes: boolean;
    themeColors?: { header: string; stripe: string; body?: string };
}

/** Worksheet rules used only when displaying cells. Smaller priorities are evaluated first. */
type WorkbookConditionalFormat = {
    range: WorkbookReadOnlyRange;
    priority: number;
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
}

interface WorkbookInputValidation {
    ranges: WorkbookReadOnlyRange[];
    allowBlank: boolean;
    choices: string[] | null;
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
}

interface WorkbookView {
    name: string;
    version: string;
    /** The document write grant, independent of worksheet and cell protections. */
    canWrite: boolean;
    canEdit: boolean;
    sheets: WorkbookSheet[];
    csrfToken: string;
    /** Identifies the workbook generation and worksheet structure for conflict recovery. */
    mergeScope?: string | null;
    /** Identifies the workbook generation for editor presence. */
    presenceScope?: string | null;
}

interface WorkbookChange {
    sheet: string;
    address: string;
    value: string;
    /** Set for formula edits. Omit for literal text, including text beginning with '='. */
    formula?: boolean;
    /** A patch with the properties to update. Custom number formats are read-only. */
    format?: Omit<WorkbookFormat, 'numberFormat'> & { numberFormat?: Exclude<WorkbookFormat['numberFormat'], 'custom'> };
    /** Send an empty value to preserve the cell's raw value and formula. */
    formatOnly?: true;
}

type WorkbookTableStyle = 'TableStyleMedium2' | 'TableStyleMedium4' | 'TableStyleMedium9' | 'TableStyleLight1';

type WorkbookEdit = { sheet: string; range: string } & (
    { kind: 'insertRow' | 'deleteRow' | 'insertColumn' | 'deleteColumn' | 'merge' | 'split' |
        'resizeTable' | 'deleteTable' | 'clearRules' | 'toggleTableTotals' } |
    { kind: 'renameTableHeader' | 'setTableColumnFormula'; name: string } |
    { kind: 'rowHeight' | 'columnWidth'; size: number } |
    { kind: 'createTable'; name?: string; header?: true } |
    { kind: 'styleTable'; type: WorkbookTableStyle } |
    { kind: 'border'; color: string } |
    { kind: 'addChart'; type: 'column' | 'line' | 'pie'; name?: string } |
    { kind: 'deleteChart'; name: string } |
    { kind: 'addRule'; type: 'colorScale' | 'dataBar' } |
    { kind: 'addRule'; type: 'comparison'; operator: 'greaterThan' | 'lessThan' | 'equal'; value: number; color: string }
);

type WorkbookWriteRequest = { version: string; csrfToken: string } &
    ({ changes: readonly WorkbookChange[] } | { edit: WorkbookEdit });

interface WorkbookClientError extends Error {
    /** HTTP status, 401 for a sign-in redirect, or 0 when a request could not be completed. */
    status: number;
}

interface WorkbookClient {
    read(signal?: AbortSignal): Promise<WorkbookView>;
    save(version: string, changes: readonly WorkbookChange[], csrfToken: string): Promise<WorkbookView>;
    saveEdit(version: string, edit: WorkbookEdit, csrfToken: string): Promise<WorkbookView>;
    preview(version: string, changes: readonly WorkbookChange[], csrfToken: string, signal?: AbortSignal): Promise<{
        version: string;
        sheets: { name: string; cells: { address: string; value: string; resultType: NonNullable<WorkbookCell['resultType']> }[];
            charts?: WorkbookChart[] | null }[];
    }>;
}

declare var WorkbookClient: {
    prototype: WorkbookClient;
    /** Accepts a GUID in 8-4-4-4-12 format and an optional same-origin API URL. */
    new (id: string, apiUrl?: string): WorkbookClient;
};
