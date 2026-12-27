using System.Xml;
using CellBridge.Client;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserWorkbookEdit(string Kind, string Sheet, string Range, double? Size = null,
    string? Name = null, string? Color = null, string? Type = null, string? Operator = null, double? Value = null,
    bool Header = true, BrowserValidationEdit? Validation = null, BrowserChartEdit? Chart = null,
    BrowserConditionalEdit? Rule = null, BrowserLinkTarget? Link = null, bool? BandedRows = null,
    string? PreviousName = null, string? PreviousRange = null, BrowserAutoFilterCriterion? Filter = null,
    BrowserTableHeaderRename[]? HeaderRenames = null);

internal sealed record BrowserAutoFilterCriterion(int Column, string[] Values, bool IncludeBlanks);

internal sealed record BrowserTableHeaderRename(string Address, string OldName, string NewName);

internal sealed record BrowserValidationEdit(string Type, bool AllowBlank, string? Operator = null,
    string? Formula1 = null, string? Formula2 = null, string[]? Choices = null, string? SourceName = null);

internal static partial class BrowserWorkbook
{
    // Only instructions authored here may reach the browser. Keep parser details private.
    internal sealed class InputException(string message, Exception? inner) : Exception(message, inner);

    internal static InvalidDataException InputError(string message, Exception? inner = null) =>
        new(message, new InputException(message, inner));

    internal static MemoryStream AuthorForSave(Stream input, BrowserWorkbookEdit edit, int maxBytes)
    {
        var updated = Author(input, edit);
        // Let the endpoint reject oversized edits without copying them first.
        // ZIP rewrites already provide a read-only, owned stream.
        if (!updated.CanWrite || updated.Length > maxBytes) return updated;
        return BrowserPackageInput.TakeAuthoringStream(updated);
    }

    internal static MemoryStream Author(Stream input, BrowserWorkbookEdit edit) =>
        WithWorkbook(input, workbook =>
        {
            if (workbook.MacroEnabled)
                throw InputError("Macro-enabled workbooks support cell edits only.");
            if (workbook.BlocksPlainEdits())
                throw InputError("Open this protected, signed, or legacy shared workbook in Excel to edit it.");
            var visible = workbook.VisibleWorksheets(MaxSheets);
            var target = visible.FirstOrDefault(sheet =>
                string.Equals(sheet.Name, edit.Sheet, StringComparison.Ordinal));
            if (target is null)
                throw InputError("Choose a visible worksheet before editing the workbook.");
            var worksheet = workbook.Sheet(target.SheetId);
            if (worksheet.IsProtected)
                throw InputError("Open this protected worksheet in Excel to edit it.");
            if (edit.Chart is not null && edit.Kind is not ("updateChart" or "positionChart" or "deleteChart"))
                throw InputError("Choose a chart before changing its settings.");
            if (edit.Rule is not null && edit.Kind is not ("editRule" or "removeRule"))
                throw InputError("Choose a conditional formatting rule before editing it.");
            if (edit.Link is not null && edit.Kind != "setInternalLink")
                throw InputError("Choose a worksheet link before changing its destination.");
            if (edit.BandedRows is not null && edit.Kind != "styleTable")
                throw InputError("Choose a table before changing row banding.");
            if ((edit.PreviousName is not null || edit.PreviousRange is not null) && edit.Kind != "editName")
                throw InputError("Choose a named range before editing its name or location.");
            if (edit.Filter is not null && edit.Kind is not ("setAutoFilterCriteria" or "clearAutoFilterCriteria"))
                throw InputError("Choose a worksheet AutoFilter before changing its criteria.");
            if (edit.HeaderRenames is not null && (edit.Kind != "createTable" || !edit.Header))
                throw InputError("Choose a table with headers before renaming them.");
            if (edit.Kind is "setInternalLink" or "removeInternalLink")
                return EditInternalLink(workbook, target.SheetId, worksheet, edit);
            if (edit.Kind is "setHyperlink" or "removeHyperlink")
                return EditExternalLink(workbook, target.SheetId, worksheet, edit);
            if (edit.Kind is "setNote" or "removeNote")
                return EditNote(workbook, target.SheetId, worksheet, edit);

            var sheetListEdit = edit.Kind is "addSheet" or "renameSheet" or "deleteSheet" or "moveSheet" or "duplicateSheet";
            if (sheetListEdit)
            {
                if (edit.Range != "A1")
                    throw InputError("Choose a worksheet before editing the workbook's sheet list.");
                if (edit.Kind == "deleteSheet" && visible.Count == 1)
                    throw InputError("The workbook must keep at least one visible worksheet.");
                if (edit.Kind == "addSheet")
                    return AddWorksheet(workbook, target.SheetId, edit.Name);
            }

            var parts = workbook.CreatePartEdit();
            MemoryStream? updated = parts is null ? workbook.CopyForAuthoring() : null;
            try
            {
                IReadOnlyList<BrowserWorkbookVisuals.ShiftedChart> shiftedCharts = [];
                var settings = new OpenSettings
                {
                    // The chart editor writes the chart part directly. Reserializing the
                    // worksheet just because we read its drawing would change other parts.
                    AutoSave = edit.Kind != "updateChart",
                    MaxCharactersInPart = Limits.MaxPartBytes,
                    MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.NoProcess, FileFormatVersions.Office2013)
                };
                using (var package = parts?.Open())
                using (var document = package is null ? SpreadsheetDocument.Open(updated!, isEditable: true, settings)
                    : SpreadsheetDocument.Open(package, settings))
                {
                    if (document.DocumentType != SpreadsheetDocumentType.Workbook ||
                        document.WorkbookPart is not { } book ||
                        workbook.TypedWorksheet(book, target.SheetId) is not { } sheet)
                        throw new InvalidDataException("Choose a visible worksheet in an .xlsx workbook.");

                    if (sheetListEdit)
                        EditWorksheetList(workbook, target, document, book, edit);
                    else
                        shiftedCharts = ApplyAuthoringEdit(workbook, target.SheetId, book, sheet, edit);
                }
                updated ??= parts!.Save();
                if (updated.Length > Limits.MaxPackageBytes)
                    throw InputError("The edited workbook exceeds the browser's file size limit.");
                if (shiftedCharts.Count > 0 && CompleteShiftedChartCaches(updated, shiftedCharts, parts) && parts is not null)
                {
                    updated.Dispose();
                    updated = parts.Save();
                }
                updated.Position = 0;
                return updated;
            }
            catch (OpenXmlPackageException error)
            {
                updated?.Dispose();
                throw new InvalidDataException("Open a valid, unencrypted .xlsx workbook in the browser.", error);
            }
            catch
            {
                updated?.Dispose();
                throw;
            }
        });

    private static IReadOnlyList<BrowserWorkbookVisuals.ShiftedChart> ApplyAuthoringEdit(
        ExcelPackage workbook, uint sheetId, WorkbookPart book, WorksheetPart sheet,
        BrowserWorkbookEdit edit)
    {
        switch (edit.Kind)
        {
            case "insertRow" or "deleteRow" or "insertColumn" or "deleteColumn" or "rowHeight" or "columnWidth" or "merge" or "split":
                return BrowserWorkbookStructure.Apply(workbook, sheetId, book, sheet, edit);
            case "freezePanes" or "showGridlines" or "hideGridlines":
                BrowserWorkbookViews.Apply(book, sheet, edit);
                break;
            case "defineName" or "removeName" or "editName":
                EditNamedRange(workbook, sheetId, book, sheet, edit);
                break;
            case "setAutoFilter" or "removeAutoFilter" or "setAutoFilterCriteria" or "clearAutoFilterCriteria":
                EditAutoFilter(workbook, sheetId, book, sheet, edit);
                break;
            case "setDropdown" or "removeDropdown" or "setValidation" or "removeValidation":
                EditValidation(workbook, sheetId, sheet, edit);
                break;
            case "createTable" or "resizeTable" or "deleteTable" or "styleTable" or "renameTable" or "border":
                BrowserWorkbookTables.Apply(book, sheet, edit, edit.Kind == "styleTable"
                    ? [] : RequireValidationEditRanges(workbook, sheetId, targetsOnly: edit.Kind == "border"),
                    edit.Kind == "createTable" && edit.Header
                        ? address => PlainWorksheet(workbook, sheetId).IsPlainCellEditable(address)
                        : null);
                break;
            case "renameTableHeader" or "toggleTableTotals" or "setTableColumnFormula" or "clearTableColumnFormula":
                BrowserWorkbookTables.ApplyColumnEdit(workbook, sheetId, book, sheet, edit,
                    RequireValidationEditRanges(workbook, sheetId));
                break;
            case "addChart" or "deleteChart" or "positionChart" or "updateChart" or
                "addRule" or "clearRules" or "editRule" or "removeRule":
                BrowserWorkbookVisuals.Apply(workbook, sheetId, book, sheet, edit);
                break;
            default:
                throw InputError("Choose a supported workbook edit.");
        }
        return [];
    }

    internal static Stylesheet CreateDefaultStylesheet() => new(
        new Fonts(new Font()) { Count = 1U },
        new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }),
            new Fill(new PatternFill { PatternType = PatternValues.Gray125 })) { Count = 2U },
        new Borders(new Border()) { Count = 1U },
        new CellStyleFormats(new CellFormat()) { Count = 1U },
        new CellFormats(new CellFormat { FormatId = 0U }) { Count = 1U },
        new CellStyles(new CellStyle { Name = "Normal", FormatId = 0U, BuiltinId = 0U }) { Count = 1U });

    internal static CalculationProperties InvalidateCalculation(WorkbookPart book, Workbook workbook)
    {
        if (book.CalculationChainPart is { } chain)
            book.DeletePart(chain);
        return RequestRecalculation(workbook);
    }

    internal static CalculationProperties RequestRecalculation(Workbook workbook)
    {
        var calculation = workbook.CalculationProperties;
        if (calculation is null)
        {
            calculation = new CalculationProperties();
            workbook.AddChild(calculation);
        }
        calculation.FullCalculationOnLoad = true;
        calculation.CalculationCompleted = false;
        return calculation;
    }

    internal static string ReadRichText(OpenXmlCompositeElement? value) => value is null ? "" :
        string.Concat(value.ChildElements.Select(child => child switch
        {
            Text text => text.Text,
            Run run => run.GetFirstChild<Text>()?.Text,
            _ => null
        }));

    internal static CellRange? ParseRange(string text)
    {
        try
        {
            return CellRange.Parse(text);
        }
        catch (ArgumentException)
        {
            return null;
        }
    }

    internal static XmlReader OpenPartReader(OpenXmlPart part, long maxCharacters) =>
        XmlReader.Create(part.GetStream(FileMode.Open, FileAccess.Read), new XmlReaderSettings
        {
            CloseInput = true,
            DtdProcessing = DtdProcessing.Prohibit,
            MaxCharactersInDocument = maxCharacters
        });
}
