using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Client.Excel;

internal sealed record ExcelAutoFilterCriterion(int Column, string[] Values, bool IncludeBlanks);

internal sealed record ExcelPlainAutoFilter(CellRange Range, ExcelAutoFilterCriterion[] Criteria)
{
    internal const int MaxValuesPerColumn = 10_000;
    internal const int MaxValueCharacters = 32_767;
    internal const int MaxCriteriaCharacters = 262_144;
    internal const int MaxRows = 10_000;
    private static readonly Regex Reference = new(
        @"\A\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}(?::\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6})?\z",
        RegexOptions.NonBacktracking);

    internal static bool TryRange(string? text, out CellRange range)
    {
        range = default;
        return text is { Length: >= 2 and <= 27 } && Reference.IsMatch(text) &&
            ExcelPlainTable.TryRange(text, out range);
    }

    internal static ExcelPlainAutoFilter? Read(XElement filter, int maxColumns)
    {
        if (!ExcelPlainTable.HasOnlyAttributes(filter, "ref") || ExcelPlainTable.HasText(filter) ||
            !TryRange((string?)filter.Attribute("ref"), out var range) ||
            range.Start.Row == range.End.Row || range.End.Row > MaxRows || range.End.Column > maxColumns)
            return null;

        var width = range.End.Column - range.Start.Column + 1;
        var criteria = new SortedDictionary<int, ExcelAutoFilterCriterion>();
        var remaining = MaxCriteriaCharacters;
        foreach (var column in filter.Elements())
        {
            if (column.Name != S + "filterColumn" || !ExcelPlainTable.HasOnlyAttributes(column, "colId", "hiddenButton", "showButton") ||
                !ExcelPlainTable.IsOff(column.Attribute("hiddenButton")) || column.Attribute("showButton")?.Value is not (null or "1" or "true") ||
                ExcelPlainTable.HasText(column) || !int.TryParse((string?)column.Attribute("colId"), NumberStyles.None,
                    CultureInfo.InvariantCulture, out var offset) || offset >= width ||
                column.Elements().Take(2).ToArray() is not [var filters] || filters.Name != S + "filters" ||
                !ExcelPlainTable.HasOnlyAttributes(filters, "blank") || ExcelPlainTable.HasText(filters) ||
                filters.Attribute("blank")?.Value is not (null or "0" or "1" or "false" or "true"))
                return null;

            var values = new List<string>();
            foreach (var value in filters.Elements())
            {
                if (values.Count == MaxValuesPerColumn || value.Name != S + "filter" || value.HasElements ||
                    ExcelPlainTable.HasText(value) || !ExcelPlainTable.HasOnlyAttributes(value, "val") ||
                    (string?)value.Attribute("val") is not { Length: > 0 } encoded)
                    return null;
                var decoded = DecodeString(encoded);
                remaining -= decoded.Length;
                if (decoded.Length > MaxValueCharacters || remaining < 0)
                    return null;
                values.Add(decoded);
            }
            var includeBlanks = IsTrue(filters.Attribute("blank"));
            var index = range.Start.Column + offset;
            if (values.Count == 0 && !includeBlanks ||
                !criteria.TryAdd(index, new(index, values.ToArray(), includeBlanks)))
                return null;
        }
        return criteria.Count == 0 ? null : new(range, criteria.Values.ToArray());
    }

    internal (int Column, HashSet<string> Values, bool IncludeBlanks)[] Matchers() =>
        Criteria.Select(criterion => (criterion.Column, criterion.Values.ToHashSet(StringComparer.Ordinal),
            criterion.IncludeBlanks)).ToArray();
}
