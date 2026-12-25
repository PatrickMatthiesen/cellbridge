using System.Text.Json;
using System.Text.Json.Serialization;

namespace CellBridge.Editors.AspNetCore;

[JsonDerivedType(typeof(BrowserPresenceLocation.Workbook))]
[JsonDerivedType(typeof(BrowserPresenceLocation.Word))]
[JsonDerivedType(typeof(BrowserPresenceLocation.WordCell))]
[JsonDerivedType(typeof(BrowserPresenceLocation.Slides))]
internal abstract record BrowserPresenceLocation
{
    private const int MaxIndex = 1_048_575;
    private const int MaxTextOffset = 16_777_216;
    private const int MaxExcelColumnIndex = 16_383;

    internal static BrowserPresenceLocation? Read(JsonElement json, string extension)
    {
        if (json.ValueKind is JsonValueKind.Undefined or JsonValueKind.Null) return null;
        if (json.ValueKind != JsonValueKind.Object) throw InvalidLocation();

        var coordinates = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var property in json.EnumerateObject())
        {
            if (property.Value.ValueKind != JsonValueKind.Number || !property.Value.TryGetInt32(out var value) ||
                value is < 0 or > MaxTextOffset || !coordinates.TryAdd(property.Name, value))
                throw InvalidLocation();
        }

        BrowserPresenceLocation location = extension switch
        {
            ".xlsx" => ReadWorkbook(),
            ".docx" when coordinates.ContainsKey("table") => new WordCell(
                Required("table", MaxIndex), Required("row", MaxIndex), Required("column", MaxIndex)),
            ".docx" => new Word(Required("anchor", MaxTextOffset), Required("head", MaxTextOffset)),
            ".pptx" => ReadSlides(),
            _ => throw InvalidLocation(),
        };
        return coordinates.Count == 0 ? location : throw InvalidLocation();

        Workbook ReadWorkbook()
        {
            var sheet = Required("sheet", BrowserWorkbook.MaxSheets - 1);
            var row = Required("row", MaxIndex);
            var column = Required("column", MaxExcelColumnIndex);
            var endRow = Optional("endRow", MaxIndex);
            var endColumn = Optional("endColumn", MaxExcelColumnIndex);
            if ((endRow is null) != (endColumn is null) || endRow < row || endColumn < column)
                throw InvalidLocation();

            return new(sheet, row, column, endRow, endColumn);
        }

        Slides ReadSlides()
        {
            var slide = Required("slide", MaxIndex);
            var shape = Optional("shape", MaxIndex);
            var row = Optional("row", MaxIndex);
            var column = Optional("column", MaxIndex);
            var paragraph = Optional("paragraph", MaxIndex);
            var anchor = Optional("anchor", MaxTextOffset);
            var head = Optional("head", MaxTextOffset);
            if ((row is null) != (column is null) || (anchor is null) != (head is null) ||
                shape is null && (row is not null || paragraph is not null || anchor is not null) ||
                paragraph is null && anchor is not null || row is not null && paragraph is not null)
                throw InvalidLocation();

            return new(slide, shape, row, column, paragraph, anchor, head);
        }

        int Required(string name, int maximum) => Optional(name, maximum) ?? throw InvalidLocation();

        int? Optional(string name, int maximum) => coordinates.Remove(name, out var value)
            ? value <= maximum ? value : throw InvalidLocation()
            : null;
    }

    private static JsonException InvalidLocation() => new("Invalid browser presence location.");

    internal sealed record Workbook(int Sheet, int Row, int Column, int? EndRow, int? EndColumn) : BrowserPresenceLocation;
    internal sealed record Word(int Anchor, int Head) : BrowserPresenceLocation;
    internal sealed record WordCell(int Table, int Row, int Column) : BrowserPresenceLocation;
    internal sealed record Slides(int Slide, int? Shape, int? Row, int? Column, int? Paragraph, int? Anchor,
        int? Head) : BrowserPresenceLocation;
}
