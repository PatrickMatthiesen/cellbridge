using System.Xml;

namespace CellBridge.Client.Excel;

internal static class ExcelDocumentPackage
{
    internal static (ExcelDocumentResult Result, MemoryStream? UpdatedPackage) Execute(Stream input,
        ExcelDocumentCommand command, string version, bool canEdit, ExcelWorkbookLimits? limits = null,
        CancellationToken cancellationToken = default)
    {
        if (Reject(command, version, canEdit) is { } rejection)
            return (rejection, null);

        limits ??= new ExcelWorkbookLimits();
        limits.Validate();
        using var buffer = new MemoryStream();
        Span<byte> chunk = stackalloc byte[8192];
        while (true)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var read = input.Read(chunk);
            if (read == 0)
                break;
            if (buffer.Length + read > Math.Min(limits.MaxPackageBytes, limits.MaxSessionBytes / 2))
                return (Unsupported("The workbook exceeds the Excel package size limit.", version), null);
            buffer.Write(chunk[..read]);
        }

        var (result, updated) = Execute(buffer.ToArray(), command, version, canEdit, limits, limits.MaxCellsPerOperation,
            cancellationToken, buffer.Capacity);
        return (result, updated is null ? null : new MemoryStream(updated, writable: false));
    }

    internal static (ExcelDocumentResult Result, byte[]? UpdatedPackage) Execute(byte[] input,
        ExcelDocumentCommand command, string version, bool canEdit, ExcelWorkbookLimits limits, int maxReadCells,
        CancellationToken cancellationToken, int inputBufferCapacity = 0)
    {
        if (Reject(command, version, canEdit) is { } rejection)
            return (rejection, null);

        try
        {
            cancellationToken.ThrowIfCancellationRequested();
            var budget = new ExcelMemoryBudget(limits.MaxSessionBytes);
            budget.Charge(input.LongLength + inputBufferCapacity);
            using var workbook = new ExcelPackage(input, limits, budget, requireStandardWorkbook: true);
            var sheets = workbook.Worksheets();
            canEdit = canEdit && !workbook.BlocksPlainEdits();
            if (command.IsWrite && !canEdit)
                return (Unsupported("The workbook is protected, signed, or tracks revisions.", version), null);

            var result = new ExcelDocumentResult(ExcelDocumentStatus.Success, Version: version, CanEdit: canEdit);
            switch (command.Operation)
            {
                case ExcelDocumentOperation.ListSheets:
                    return (result with { Sheets = sheets, Date1904 = workbook.Date1904 }, null);
                case ExcelDocumentOperation.ReadRange:
                    var target = GetWorksheet(workbook, command.SheetId!.Value);
                    var cells = ExcelWorkbook.ReadRange(target, command.Range!,
                        Math.Min(maxReadCells, limits.MaxCellsPerOperation), budget, cancellationToken);
                    return (result with { Cells = cells, CanEdit = canEdit && !target.IsProtected }, null);
                case ExcelDocumentOperation.AddSheet:
                    var sheetId = workbook.AddSheet(command.SheetName!);
                    cancellationToken.ThrowIfCancellationRequested();
                    return (result with { AddedSheetId = sheetId }, workbook.Save());
                case ExcelDocumentOperation.ClearRange:
                    var edits = CellRange.Parse(command.Range!).Enumerate(limits.MaxCellsPerOperation)
                        .Select(address => new ExcelCellEdit(address.ToString(), ExcelCellValue.Blank));
                    return (result, Apply(workbook, [(command.SheetId!.Value, edits)], limits, budget, cancellationToken));
                case ExcelDocumentOperation.SetCells:
                    var groups = command.Sheets!.Select(group => group is null || group.Edits is not { Count: > 0 }
                        ? throw new ArgumentException("Each worksheet group must contain cell edits.")
                        : (group.SheetId, (IEnumerable<ExcelCellEdit>)group.Edits));
                    return (result, Apply(workbook, groups, limits, budget, cancellationToken));
                default:
                    return (InvalidCommand(), null);
            }
        }
        catch (ArgumentException)
        {
            return (InvalidCommand(), null);
        }
        catch (KeyNotFoundException)
        {
            return (new(ExcelDocumentStatus.NotFound, "The requested sheet was not found.", version), null);
        }
        catch (Exception error) when (error is InvalidDataException or InvalidOperationException or NotSupportedException
            or XmlException or FormatException or OverflowException)
        {
            return (Unsupported("The workbook or requested cells use unsupported Excel content.", version), null);
        }
    }

    private static byte[]? Apply(ExcelPackage workbook, IEnumerable<(uint SheetId, IEnumerable<ExcelCellEdit> Edits)> groups,
        ExcelWorkbookLimits limits, ExcelMemoryBudget budget, CancellationToken cancellationToken)
    {
        var targets = new Dictionary<uint, (ExcelWorksheet Sheet, Dictionary<CellAddress, ExcelCellValue> Edits)>();
        var remaining = limits.MaxCellsPerOperation;
        foreach (var (sheetId, edits) in groups)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (sheetId == 0 || targets.ContainsKey(sheetId))
                throw new ArgumentException("Supply one edit group per worksheet.", nameof(groups));

            var sheet = GetWorksheet(workbook, sheetId);
            if (sheet.IsProtected)
                throw new NotSupportedException("The worksheet is protected.");
            var changes = ExcelWorkbook.ParseEdits(edits, remaining, budget);
            remaining -= changes.Count;
            foreach (var address in changes.Keys)
            {
                cancellationToken.ThrowIfCancellationRequested();
                sheet.CheckEditable(address);
            }
            ExcelWorkbook.FormulaBindingConflict(null, workbook, sheetId, changes);
            targets.Add(sheetId, (sheet, changes));
        }

        var changed = false;
        foreach (var (sheetId, target) in targets)
        {
            cancellationToken.ThrowIfCancellationRequested();
            changed |= ExcelWorkbook.ApplyChangedCells(workbook, sheetId, target.Sheet, target.Edits);
        }
        if (!changed)
            return null;

        workbook.RequestRecalculation();
        cancellationToken.ThrowIfCancellationRequested();
        return workbook.Save();
    }

    private static ExcelWorksheet GetWorksheet(ExcelPackage workbook, uint sheetId)
    {
        if (!workbook.HasSheet(sheetId))
            throw new KeyNotFoundException();
        if (!workbook.IsWorksheet(sheetId))
            throw new NotSupportedException("Only worksheets support cell operations.");
        return workbook.Sheet(sheetId);
    }

    private static ExcelDocumentResult? Reject(ExcelDocumentCommand command, string version, bool canEdit)
    {
        ArgumentNullException.ThrowIfNull(command);
        if (!command.IsValid())
            return InvalidCommand();
        if (command.IsWrite && !canEdit)
            return new(ExcelDocumentStatus.AccessDenied, "The session does not allow workbook edits.", version, false);
        if (command.Version is { } requested && !string.Equals(version, requested, StringComparison.Ordinal))
            return new(ExcelDocumentStatus.Conflict, "The workbook version changed. Read the workbook again.", version);
        return null;
    }

    private static ExcelDocumentResult Unsupported(string message, string version) =>
        new(ExcelDocumentStatus.Unsupported, message, version);

    internal static ExcelDocumentResult InvalidCommand() =>
        new(ExcelDocumentStatus.InvalidCommand, "The Excel operation, range, or cell edits are invalid.");
}
