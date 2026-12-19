using System.Globalization;
using System.Xml.Linq;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Client.Excel;

internal sealed record ExcelPlainTable(CellRange Range, CellRange[] LockedRanges)
{
    private static readonly XName RevisionUid = XName.Get("uid", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision");
    private static readonly XName ColumnUid = XName.Get("uid", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3");
    private static readonly XName Ignorable = XName.Get("Ignorable", "http://schemas.openxmlformats.org/markup-compatibility/2006");

    internal static ExcelPlainTable? Read(XElement table, int maxRanges)
    {
        if (!HasOnlyAttributes(table, "id", "name", "displayName", "ref", "tableType",
                "headerRowCount", "totalsRowCount", "totalsRowShown", "insertRow", "insertRowShift",
                "published", "comment", "headerRowDxfId", "dataDxfId", "totalsRowDxfId",
                "headerRowBorderDxfId", "tableBorderDxfId", "totalsRowBorderDxfId",
                "headerRowCellStyle", "dataCellStyle", "totalsRowCellStyle", RevisionUid, Ignorable) ||
            !HasUnsignedId(table) || !HasValidFormats(table) || HasText(table) ||
            string.IsNullOrWhiteSpace((string?)table.Attribute("displayName")) ||
            (string?)table.Attribute("tableType") is not (null or "worksheet") ||
            !IsOff(table.Attribute("insertRow")) || !IsOff(table.Attribute("insertRowShift")) ||
            !IsOff(table.Attribute("published")) || !IsBoolean(table.Attribute("totalsRowShown")) ||
            !TryRange((string?)table.Attribute("ref"), out var range) ||
            !TryRowCount(table, "headerRowCount", 1, out var headers) ||
            !TryRowCount(table, "totalsRowCount", 0, out var totals) ||
            headers + totals > range.End.Row - range.Start.Row + 1)
            return null;

        var children = table.Elements().Take(4).ToArray();
        var columns = table.Element(S + "tableColumns");
        var filter = table.Element(S + "autoFilter");
        var style = table.Element(S + "tableStyleInfo");
        if (columns is null ||
            children.Length != 1 + (filter is null ? 0 : 1) + (style is null ? 0 : 1) ||
            children.Any(child => child != columns && child != filter && child != style) ||
            filter is not null && (headers == 0 || !IsInactiveFilter(filter, allowRevisionUid: true) ||
                !TryRange((string?)filter.Attribute("ref"), out var filterRange) ||
                filterRange != new CellRange(range.Start, range.End with { Row = range.End.Row - totals })) ||
            style is not null && (!HasOnlyAttributes(style, "name", "showFirstColumn", "showLastColumn",
                "showRowStripes", "showColumnStripes") || style.HasElements || HasText(style) ||
                style.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration && attribute.Name != "name" && !IsBoolean(attribute))))
            return null;

        var width = range.End.Column - range.Start.Column + 1;
        var definitions = columns.Elements().Take(width + 1).ToArray();
        if (definitions.Length != width || HasText(columns) ||
            !HasOnlyAttributes(columns, "count") || !HasCount(columns, width))
            return null;

        var locked = new List<CellRange>();
        if (headers != 0)
            locked.Add(new CellRange(range.Start, range.End with { Row = range.Start.Row }));
        if (totals != 0)
            locked.Add(new CellRange(range.Start with { Row = range.End.Row }, range.End));

        var ids = new HashSet<uint>();
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var bodyStart = range.Start.Row + headers;
        var bodyEnd = range.End.Row - totals;
        for (var index = 0; index < definitions.Length; index++)
        {
            var column = definitions[index];
            if (column.Name != S + "tableColumn" ||
                !HasOnlyAttributes(column, "id", "name", "totalsRowFunction", "totalsRowLabel",
                    "headerRowDxfId", "dataDxfId", "totalsRowDxfId", "headerRowCellStyle",
                    "dataCellStyle", "totalsRowCellStyle", ColumnUid) ||
                !HasUnsignedId(column) || !HasValidFormats(column) || HasText(column) || !ids.Add((uint)column.Attribute("id")!) ||
                (string?)column.Attribute("name") is not { Length: > 0 } name || !names.Add(name) ||
                (string?)column.Attribute("totalsRowFunction") is not
                    (null or "none" or "sum" or "min" or "max" or "average" or "count" or "countNums" or "stdDev" or "var" or "custom"))
                return null;

            var calculated = column.Element(S + "calculatedColumnFormula");
            var total = column.Element(S + "totalsRowFormula");
            if (column.Elements().Count() != (calculated is null ? 0 : 1) + (total is null ? 0 : 1) ||
                column.Elements().Any(child => child != calculated && child != total) ||
                calculated is not null && !IsSimpleFormula(calculated) ||
                total is not null && (totals == 0 || !IsSimpleFormula(total)))
                return null;
            if (calculated is not null && bodyStart <= bodyEnd)
            {
                if (locked.Count >= maxRanges)
                    return null;
                var columnIndex = range.Start.Column + index;
                locked.Add(new CellRange(new CellAddress(bodyStart, columnIndex), new CellAddress(bodyEnd, columnIndex)));
            }
        }
        return locked.Count <= maxRanges ? new ExcelPlainTable(range, locked.ToArray()) : null;
    }

    internal static bool IsInactiveFilter(XElement filter, bool allowRevisionUid = false) =>
        !filter.HasElements && !HasText(filter) &&
        HasOnlyAttributes(filter, allowRevisionUid ? ["ref", RevisionUid] : ["ref"]) &&
        TryRange((string?)filter.Attribute("ref"), out _);

    internal static bool HasOnlyAttributes(XElement element, params XName[] allowed) =>
        element.Attributes().All(attribute => attribute.IsNamespaceDeclaration || allowed.Contains(attribute.Name));

    internal static bool HasCount(XElement element, int actual) =>
        element.Attribute("count") is not { } count ||
        int.TryParse(count.Value, NumberStyles.None, CultureInfo.InvariantCulture, out var declared) && declared == actual;

    internal static bool HasText(XElement element) =>
        element.Nodes().OfType<XText>().Any(text => !string.IsNullOrWhiteSpace(text.Value));

    internal static bool TryRange(string? text, out CellRange range)
    {
        range = default;
        if (text is not { Length: > 0 and <= 27 })
            return false;
        try
        {
            range = CellRange.Parse(text);
            return true;
        }
        catch (ArgumentException)
        {
            return false;
        }
    }

    internal static bool Intersects(CellRange left, CellRange right) =>
        left.Start.Row <= right.End.Row && right.Start.Row <= left.End.Row &&
        left.Start.Column <= right.End.Column && right.Start.Column <= left.End.Column;

    internal static bool IsOff(XAttribute? attribute) => attribute?.Value is null or "0" or "false";

    private static bool IsBoolean(XAttribute? attribute) => IsOff(attribute) || attribute?.Value is "1" or "true";

    private static bool HasUnsignedId(XElement element) =>
        uint.TryParse((string?)element.Attribute("id"), NumberStyles.None, CultureInfo.InvariantCulture, out var id) && id != 0;

    private static bool HasValidFormats(XElement element) =>
        element.Attributes().Where(attribute => attribute.Name.LocalName.EndsWith("DxfId", StringComparison.Ordinal))
            .All(attribute => uint.TryParse(attribute.Value, NumberStyles.None, CultureInfo.InvariantCulture, out _));

    private static bool TryRowCount(XElement table, string name, int fallback, out int count)
    {
        count = fallback;
        return table.Attribute(name) is not { } attribute ||
            int.TryParse(attribute.Value, NumberStyles.None, CultureInfo.InvariantCulture, out count) && count is 0 or 1;
    }

    private static bool IsSimpleFormula(XElement formula) =>
        !formula.HasElements && HasOnlyAttributes(formula, "array") && IsOff(formula.Attribute("array")) &&
        !string.IsNullOrWhiteSpace(formula.Value);
}
