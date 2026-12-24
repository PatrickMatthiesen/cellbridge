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
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserInputValidation[]? Validations = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserInternalLink[]? InternalLinks = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserConditionalFormat[]? ConditionalFormats = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserReadOnlyRange[]? TableInputs = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserNativeTable[]? Tables = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] int FrozenRows = 0,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] int FrozenColumns = 0,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanEditDropdowns = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] IReadOnlyDictionary<string, string>? NamedRanges = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanEditValidations = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserReadOnlyRange? AutoFilter = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanEditAutoFilter = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] IReadOnlyDictionary<string, string>? LocalNamedRanges = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserAutoFilterCriterion[]? AutoFilterCriteria = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanEditAutoFilterCriteria = false)
{
    internal static BrowserSheetLayout Read(ExcelWorksheet worksheet, CellRange grid, BrowserWorkbookFormats formats,
        IReadOnlyDictionary<uint, BrowserCellAppearance> appearances,
        IReadOnlyDictionary<int, uint> rowAppearances, IReadOnlyDictionary<int, uint> columnAppearances, bool readOnly,
        ExcelPackage workbook, uint sheetId, IReadOnlyDictionary<string, string>? namedRanges,
        IReadOnlyDictionary<string, string>? localNamedRanges)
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
        var links = BrowserWorkbook.ReadInternalLinks(workbook, sheetId, worksheet, grid, rows, columns, readOnly);
        // Preserve the presence of validation when all its ranges are outside the browser grid.
        var validations = readOnly || worksheet.PlainValidations.Length == 0 ? null
            : worksheet.PlainValidations.Select(rule => new BrowserInputValidation(
                rule.Ranges.Where(range => range.Start.Row <= grid.End.Row && range.Start.Column <= grid.End.Column)
                    .Select(range => new BrowserReadOnlyRange(range.Start.Row, range.Start.Column,
                        Math.Min(range.End.Row, grid.End.Row), Math.Min(range.End.Column, grid.End.Column))).ToArray(),
                rule.AllowBlank, rule.Choices, rule.Numeric is { Operator: "between", First: var minimum } ? minimum : null,
                rule.Numeric is { Operator: "between", Second: var maximum } ? maximum : null,
                rule.Prompt, rule.Error, rule.LiteralList, rule.Numeric?.IsDecimal == true,
                rule.Numeric is null ? "list" : rule.Numeric.IsDecimal ? "decimal" : "whole",
                rule.Numeric?.Operator, rule.Numeric?.Formula1, rule.Numeric?.Formula2, rule.SourceName,
                BrowserWorkbook.CanEditValidationRule(worksheet, rule, grid)))
                .Where(rule => rule.Ranges.Length > 0).ToArray();
        var tableInputs = readOnly ? [] : worksheet.PlainTables.Where(range => ExcelPlainTable.Intersects(range, grid))
            .Select(range => new BrowserReadOnlyRange(Math.Max(range.Start.Row, grid.Start.Row),
                Math.Max(range.Start.Column, grid.Start.Column), Math.Min(range.End.Row, grid.End.Row),
                Math.Min(range.End.Column, grid.End.Column))).ToArray();
        workbook.Charge(64L * tableInputs.Length);
        var (frozenRows, frozenColumns) = BrowserWorkbookViews.ReadFrozenPanes(workbook.LoadedWorksheetRoot(sheetId), grid);
        var (autoFilter, canEditAutoFilter, criteria, canEditCriteria) =
            BrowserWorkbook.ReadAutoFilter(workbook, sheetId, worksheet, grid, readOnly);
        return new(Dimension(worksheet.DefaultRowHeight, false, 409), Dimension(worksheet.DefaultColumnWidth, false, 255),
            worksheet.ShowGridLines, rows, columns, merges, formats.Read(0), appearances, rowAppearances, columnAppearances,
            validations,
            links, BrowserConditionalFormatting.Read(workbook, sheetId, grid, formats),
            tableInputs.Length == 0 ? null : tableInputs, ReadTables(workbook, sheetId, grid, formats),
            frozenRows, frozenColumns, !readOnly && worksheet.CanEditDropdowns, namedRanges,
            !readOnly && worksheet.CanEditValidations, autoFilter, canEditAutoFilter, localNamedRanges,
            criteria, canEditCriteria);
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
            var calculated = part.Element(S + "tableColumns")?.Elements(S + "tableColumn")
                .Take(range.End.Column - range.Start.Column + 1)
                .Select((column, index) => (Column: column, Index: range.Start.Column + index))
                .Where(entry => entry.Column.Element(S + "calculatedColumnFormula") is not null)
                .Select(entry => entry.Index).ToArray();
            workbook.Charge(128L + (name.Length + (styleName?.Length ?? 0)) * 2L + (colors is null ? 0 : 128) +
                (calculated?.Length ?? 0) * sizeof(int));
            tables.Add(new(new(range.Start.Row, range.Start.Column, range.End.Row, range.End.Column),
                name, styleName, !uint.TryParse((string?)part.Attribute("headerRowCount"), out var headers) || headers != 0,
                (string?)style?.Attribute("showRowStripes") is "1" or "true", colors,
                CalculatedColumns: calculated is { Length: > 0 } ? calculated : null));
        }
        return tables.Count == 0 ? null : tables.ToArray();
    }

    private static double? Dimension(double? size, bool hidden, double maximum) =>
        hidden ? 0 : size is >= 0 && double.IsFinite(size.Value) ? Math.Min(size.Value, maximum) : null;
}

internal sealed record BrowserInputValidation(BrowserReadOnlyRange[] Ranges, bool AllowBlank,
    string[]? Choices, double? Minimum, double? Maximum, string? Prompt, string? Error,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool LiteralList,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool Decimal,
    string Type,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Operator,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Formula1,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Formula2,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? SourceName,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool Editable);

internal sealed record BrowserInternalLink(string Address, string TargetSheet, string TargetAddress,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool Editable = false);

internal sealed record BrowserNativeTable(BrowserReadOnlyRange Range, string Name, string? Style, bool Header, bool ShowRowStripes,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserTableThemeColors? ThemeColors,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string[]? EditableHeaders = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] int[]? CalculatedColumns = null);

internal sealed record BrowserTableThemeColors(string Header, string Stripe,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Body = null);
