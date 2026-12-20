using System.Xml;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserWorkbookEdit(string Kind, string Sheet, string Range, double? Size = null,
    string? Name = null, string? Color = null, string? Type = null, string? Operator = null, double? Value = null,
    bool Header = true);

internal static partial class BrowserWorkbook
{
    internal static MemoryStream Author(Stream input, BrowserWorkbookEdit edit) =>
        WithWorkbook(input, workbook =>
        {
            if (workbook.BlocksPlainEdits())
                throw new InvalidDataException("Open this protected, signed, or legacy shared workbook in Excel to edit it.");
            var target = workbook.VisibleWorksheets(MaxSheets).FirstOrDefault(sheet =>
                string.Equals(sheet.Name, edit.Sheet, StringComparison.Ordinal));
            if (target is null)
                throw new InvalidDataException("Choose a visible worksheet before editing the workbook.");
            if (workbook.Sheet(target.SheetId).IsProtected)
                throw new InvalidDataException("Open this protected worksheet in Excel to edit it.");

            var updated = workbook.CopyForAuthoring();
            try
            {
                using (var document = SpreadsheetDocument.Open(updated, isEditable: true, new OpenSettings
                {
                    MaxCharactersInPart = Limits.MaxPartBytes,
                    MarkupCompatibilityProcessSettings = new(MarkupCompatibilityProcessMode.NoProcess, FileFormatVersions.Office2013)
                }))
                {
                    if (document.DocumentType != SpreadsheetDocumentType.Workbook ||
                        document.WorkbookPart is not { } book ||
                        workbook.TypedWorksheet(book, target.SheetId) is not { } sheet)
                        throw new InvalidDataException("Choose a visible worksheet in an .xlsx workbook.");

                    ApplyAuthoringEdit(workbook, target.SheetId, book, sheet, edit);
                }
                updated.Position = 0;
                return updated;
            }
            catch (OpenXmlPackageException error)
            {
                updated.Dispose();
                throw new InvalidDataException("Open a valid, unencrypted .xlsx workbook in the browser.", error);
            }
            catch
            {
                updated.Dispose();
                throw;
            }
        });

    private static void ApplyAuthoringEdit(ExcelPackage workbook, uint sheetId, WorkbookPart book, WorksheetPart sheet,
        BrowserWorkbookEdit edit)
    {
        switch (edit.Kind)
        {
            case "insertRow" or "deleteRow" or "insertColumn" or "deleteColumn" or "rowHeight" or "columnWidth" or "merge" or "split":
                BrowserWorkbookStructure.Apply(book, sheet, edit);
                break;
            case "createTable" or "resizeTable" or "deleteTable" or "styleTable" or "border":
                BrowserWorkbookTables.Apply(book, sheet, edit);
                break;
            case "renameTableHeader" or "toggleTableTotals" or "setTableColumnFormula":
                BrowserWorkbookTables.ApplyColumnEdit(book, sheet, edit);
                break;
            case "addChart" or "deleteChart" or "addRule" or "clearRules":
                BrowserWorkbookVisuals.Apply(workbook, sheetId, book, sheet, edit);
                break;
            default:
                throw new InvalidDataException("Choose a supported workbook edit.");
        }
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
