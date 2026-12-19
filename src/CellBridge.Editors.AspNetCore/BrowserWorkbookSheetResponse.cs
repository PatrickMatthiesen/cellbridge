using System.Text.Json.Serialization;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserWorkbookSheetResponse(
    string Name, IEnumerable<BrowserWorkbookSheetResponse.Cell> Cells, bool ReadOnly,
    BrowserReadOnlyRange[] ReadOnlyRanges, bool Date1904,
    IReadOnlyDictionary<int, BrowserCellFormat> RowFormats, IReadOnlyDictionary<int, BrowserCellFormat> ColumnFormats,
    BrowserSheetLayout Layout,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserWorkbookChart[]? Charts,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] IReadOnlyList<BrowserCellFormat>? CellFormats)
{
    internal static BrowserWorkbookSheetResponse Create(BrowserSheet sheet)
    {
        var formatReferences = new Dictionary<BrowserCellFormat, object?>();
        var cellFormats = new List<BrowserCellFormat>();
        foreach (var cell in sheet.Cells)
        {
            if (cell.Format is not { } format)
                continue;
            if (formatReferences.TryGetValue(format, out var reference))
            {
                if (reference is null)
                {
                    // Box the index once so all cells sharing the format can write the same number.
                    formatReferences[format] = cellFormats.Count;
                    cellFormats.Add(format);
                }
            }
            else
            {
                formatReferences.Add(format, null);
            }
        }

        return new(sheet.Name, ProjectCells(), sheet.ReadOnly, sheet.ReadOnlyRanges, sheet.Date1904,
            sheet.RowFormats, sheet.ColumnFormats, sheet.Layout, sheet.Charts, cellFormats.Count == 0 ? null : cellFormats);

        IEnumerable<Cell> ProjectCells()
        {
            foreach (var cell in sheet.Cells)
            {
                var format = cell.Format is { } original ? formatReferences[original] ?? original : null;
                yield return new(cell.Address, cell.Value, cell.Formula, cell.ReadOnly, cell.Calculated, cell.RawType,
                    format, cell.ResultType, cell.AppearanceId);
            }
        }
    }

    internal readonly record struct Cell(
        string Address, string Value, string? Formula, bool ReadOnly, bool Calculated, string? RawType,
        [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] object? Format,
        [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? ResultType,
        [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] uint? AppearanceId);
}
