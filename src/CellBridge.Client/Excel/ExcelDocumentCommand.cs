using System.Text.Json.Serialization;

namespace CellBridge.Client.Excel;

/// <summary>Executes typed operations on a single workbook.</summary>
public interface IExcelDocumentSession
{
    Task<ExcelDocumentResult> ExecuteAsync(ExcelDocumentCommand command, CancellationToken cancellationToken = default);
}

public enum ExcelDocumentOperation
{
    ListSheets,
    ReadRange,
    SetCells,
    ClearRange,
    AddSheet,
}

/// <summary>A group of cell edits for one worksheet in a workbook-wide batch.</summary>
public sealed record ExcelSheetEdits([property: JsonRequired] uint SheetId,
    [property: JsonRequired] IReadOnlyList<ExcelCellEdit> Edits);

/// <summary>Addresses a workbook operation. Writes require the exact provider version returned by a read.</summary>
public sealed record ExcelDocumentCommand([property: JsonRequired] ExcelDocumentOperation Operation,
    string? Version = null, uint? SheetId = null, string? Range = null,
    IReadOnlyList<ExcelSheetEdits>? Sheets = null, string? SheetName = null)
{
    internal bool IsWrite => Operation is ExcelDocumentOperation.SetCells or ExcelDocumentOperation.ClearRange or
        ExcelDocumentOperation.AddSheet;

    internal bool IsValid() => (Version is null ? !IsWrite : !string.IsNullOrWhiteSpace(Version)) && (Operation switch
    {
        ExcelDocumentOperation.ListSheets => SheetId is null && Range is null && Sheets is null && SheetName is null,
        ExcelDocumentOperation.ReadRange or ExcelDocumentOperation.ClearRange =>
            SheetId is > 0 && !string.IsNullOrWhiteSpace(Range) && Sheets is null && SheetName is null,
        ExcelDocumentOperation.SetCells => SheetId is null && Range is null && Sheets is { Count: > 0 } && SheetName is null,
        ExcelDocumentOperation.AddSheet => SheetId is null && Range is null && Sheets is null && !string.IsNullOrWhiteSpace(SheetName),
        _ => false,
    });
}

public enum ExcelDocumentStatus
{
    Success,
    Conflict,
    BaseRevisionUnavailable,
    NotFound,
    Unsupported,
    AccessDenied,
    RequestFailed,
    RetryExhausted,
    OutcomeUnknown,
    InvalidCommand,
    AcknowledgedButUnverified,
    ContentMismatch,
}

/// <summary>The operation outcome and its provider-scoped workbook version, when available.</summary>
public sealed record ExcelDocumentResult(ExcelDocumentStatus Status, string? Message = null, string? Version = null,
    bool? CanEdit = null, IReadOnlyList<ExcelSheet>? Sheets = null, bool? Date1904 = null,
    IReadOnlyList<ExcelCell>? Cells = null, uint? AddedSheetId = null);
