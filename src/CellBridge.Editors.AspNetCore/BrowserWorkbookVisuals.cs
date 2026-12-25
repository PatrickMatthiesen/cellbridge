using System.Globalization;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookVisuals
{
    internal static void Apply(ExcelPackage workbook, uint sheetId, WorkbookPart book, WorksheetPart sheet, BrowserWorkbookEdit edit)
    {
        var worksheet = sheet.Worksheet ?? throw new InvalidDataException("The selected worksheet is missing.");
        switch (edit.Kind)
        {
            case "addChart":
                AddChart(workbook, sheetId, book, sheet, worksheet, ReadRange(edit.Range), edit);
                break;
            case "updateChart":
                UpdateChart(workbook, book, sheet, worksheet, edit.Chart);
                break;
            case "deleteChart":
                DeleteChart(sheet, worksheet, edit.Chart?.Id, edit.Name);
                break;
            case "positionChart":
                PositionChart(sheet, worksheet, edit.Chart?.Id, edit.Name, ReadRange(edit.Range));
                break;
            case "addRule":
                AddRule(book, worksheet, ReadRange(edit.Range), edit);
                break;
            case "editRule" or "removeRule":
                EditRule(workbook, sheetId, book, worksheet, edit);
                break;
            case "clearRules":
                ClearRules(worksheet, ReadRange(edit.Range));
                break;
            default:
                throw new InvalidDataException("This workbook visual command is not supported.");
        }
    }

    private static CellRange ReadRange(string? text) => ParseGridRange(text) ??
        throw new InvalidDataException("Select a valid range inside the editable grid.");

    private static CellRange? ParseGridRange(string? text) =>
        text is { Length: > 0 and <= 32 } && BrowserWorkbook.ParseRange(text) is { } range &&
        BrowserWorkbook.Grid.Contains(range.Start) && BrowserWorkbook.Grid.Contains(range.End) ? range : null;

    private static string NumberText(double value) => value.ToString("R", CultureInfo.InvariantCulture);
}
