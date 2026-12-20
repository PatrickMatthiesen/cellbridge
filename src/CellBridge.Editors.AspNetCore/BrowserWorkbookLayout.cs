using System.Text.Json.Serialization;
using CellBridge.Client.Excel;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserSheetLayout(
    double? DefaultRowHeight, double? DefaultColumnWidth, bool ShowGridLines,
    IReadOnlyDictionary<int, double> RowHeights, IReadOnlyDictionary<int, double> ColumnWidths,
    BrowserReadOnlyRange[] Merges, BrowserCellFormat? DefaultFormat,
    IReadOnlyDictionary<uint, BrowserCellAppearance> Appearances,
    IReadOnlyDictionary<int, uint> RowAppearances, IReadOnlyDictionary<int, uint> ColumnAppearances,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool ValidatedInputsOnly = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserInputValidation[]? Validations = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserInternalLink[]? InternalLinks = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserConditionalFormat[]? ConditionalFormats = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserReadOnlyRange[]? TableInputs = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserNativeTable[]? Tables = null)
{
    internal static BrowserSheetLayout Read(ExcelWorksheet worksheet, CellRange grid, BrowserWorkbookFormats formats,
        IReadOnlyDictionary<uint, BrowserCellAppearance> appearances,
        IReadOnlyDictionary<int, uint> rowAppearances, IReadOnlyDictionary<int, uint> columnAppearances, bool readOnly,
        ExcelPackage workbook, uint sheetId)
    {
        var rows = new Dictionary<int, double>();
        foreach (var (index, height, hidden) in worksheet.RowDimensions(grid.End.Row))
            if (Dimension(height, hidden, 409) is { } size)
                rows.Add(index, size);

        var columns = new Dictionary<int, double>();
        foreach (var (min, max, width, hidden) in worksheet.ColumnDimensions())
        {
            var size = Dimension(width, hidden, 255);
            for (var index = min; index <= Math.Min(max, grid.End.Column); index++)
            {
                if (size is { } value)
                    columns[index] = value;
                else
                    columns.Remove(index);
            }
        }

        var merges = worksheet.MergedRanges.Where(range => grid.Contains(range.Start))
            .Select(range => new BrowserReadOnlyRange(range.Start.Row, range.Start.Column,
                Math.Min(range.End.Row, grid.End.Row), Math.Min(range.End.Column, grid.End.Column))).ToArray();
        var links = worksheet.InternalLinks(grid)
            .Where(link => rows.GetValueOrDefault(link.Source.Row, 1) != 0 && columns.GetValueOrDefault(link.Source.Column, 1) != 0 &&
                !worksheet.MergedRanges.Any(range => range.Contains(link.Source) && range.Start != link.Source))
            .Select(link => new BrowserInternalLink(link.Source.ToString(), link.TargetSheet, link.Target.ToString())).ToArray();
        var validations = readOnly ? [] : worksheet.PlainValidations.Select(rule => new BrowserInputValidation(
            rule.Ranges.Where(range => range.Start.Row <= grid.End.Row && range.Start.Column <= grid.End.Column)
                .Select(range => new BrowserReadOnlyRange(range.Start.Row, range.Start.Column,
                    Math.Min(range.End.Row, grid.End.Row), Math.Min(range.End.Column, grid.End.Column))).ToArray(),
            rule.AllowBlank, rule.Choices, rule.Minimum, rule.Maximum, rule.Prompt, rule.Error))
            .Where(rule => rule.Ranges.Length > 0).ToArray();
        var tableInputs = readOnly ? [] : worksheet.PlainTables.Where(range => ExcelPlainTable.Intersects(range, grid))
            .Select(range => new BrowserReadOnlyRange(Math.Max(range.Start.Row, grid.Start.Row),
                Math.Max(range.Start.Column, grid.Start.Column), Math.Min(range.End.Row, grid.End.Row),
                Math.Min(range.End.Column, grid.End.Column))).ToArray();
        workbook.Charge(64L * tableInputs.Length);
        return new(Dimension(worksheet.DefaultRowHeight, false, 409), Dimension(worksheet.DefaultColumnWidth, false, 255),
            worksheet.ShowGridLines, rows, columns, merges, formats.Read(0), appearances, rowAppearances, columnAppearances,
            !readOnly && worksheet.PlainValidations.Length > 0, validations.Length == 0 ? null : validations,
            links.Length == 0 ? null : links, BrowserConditionalFormatting.Read(workbook, sheetId, grid, formats),
            tableInputs.Length == 0 ? null : tableInputs, ReadTables(workbook, sheetId, grid, formats));
    }

    private static BrowserNativeTable[]? ReadTables(ExcelPackage workbook, uint sheetId, CellRange grid, BrowserWorkbookFormats formats)
    {
        if (workbook.LoadedWorksheetRoot(sheetId) is not { } sheet || sheet.Element(S + "tableParts") is null ||
            workbook.PlainTableParts(sheet, workbook.SheetPath(sheetId), 128) is not { } parts)
            return null;
        var tables = new List<BrowserNativeTable>();
        foreach (var part in parts)
        {
            if (!ExcelPlainTable.TryRange((string?)part.Attribute("ref"), out var range) ||
                !ExcelPlainTable.Intersects(range, grid) ||
                (string?)part.Attribute("displayName") is not { Length: > 0 and <= 255 } name)
                continue;
            var style = part.Element(S + "tableStyleInfo");
            var styleName = (string?)style?.Attribute("name") is { Length: > 0 and <= 255 } styleLabel ? styleLabel : null;
            var colors = formats.ReadTableThemeColors(styleName);
            workbook.Charge(128L + (name.Length + (styleName?.Length ?? 0)) * 2L + (colors is null ? 0 : 128));
            tables.Add(new(new(range.Start.Row, range.Start.Column, range.End.Row, range.End.Column),
                name, styleName, !uint.TryParse((string?)part.Attribute("headerRowCount"), out var headers) || headers != 0,
                (string?)style?.Attribute("showRowStripes") is "1" or "true", colors));
        }
        return tables.Count == 0 ? null : tables.ToArray();
    }

    private static double? Dimension(double? size, bool hidden, double maximum) =>
        hidden ? 0 : size is >= 0 && double.IsFinite(size.Value) ? Math.Min(size.Value, maximum) : null;
}

internal sealed record BrowserInputValidation(BrowserReadOnlyRange[] Ranges, bool AllowBlank,
    string[]? Choices, long? Minimum, long? Maximum, string? Prompt, string? Error);

internal sealed record BrowserInternalLink(string Address, string TargetSheet, string TargetAddress);

internal sealed record BrowserNativeTable(BrowserReadOnlyRange Range, string Name, string? Style, bool Header, bool ShowRowStripes,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserTableThemeColors? ThemeColors);

internal sealed record BrowserTableThemeColors(string Header, string Stripe,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Body = null);
