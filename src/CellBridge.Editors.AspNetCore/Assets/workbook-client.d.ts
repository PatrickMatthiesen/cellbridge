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
    format?: WorkbookFormat | null;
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
    /** Formats for missing cells, keyed by 1-based row and column numbers. A row format takes precedence. */
    rowFormats?: Record<string, WorkbookFormat>;
    columnFormats?: Record<string, WorkbookFormat>;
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

interface WorkbookClientError extends Error {
    /** HTTP status, 401 for a sign-in redirect, or 0 when a request could not be completed. */
    status: number;
}

interface WorkbookClient {
    read(signal?: AbortSignal): Promise<WorkbookView>;
    save(version: string, changes: readonly WorkbookChange[], csrfToken: string): Promise<WorkbookView>;
}

declare var WorkbookClient: {
    prototype: WorkbookClient;
    /** Accepts a GUID in 8-4-4-4-12 format and an optional same-origin API URL. */
    new (id: string, apiUrl?: string): WorkbookClient;
};
