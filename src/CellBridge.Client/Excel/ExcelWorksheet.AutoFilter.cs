using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Client.Excel;

internal sealed partial class ExcelWorksheet
{
    internal ExcelPlainAutoFilter? PlainAutoFilter { get; private set; }

    private bool ReadPlainAutoFilter(int maxColumns, out ExcelPlainAutoFilter? active)
    {
        active = null;
        var filters = _root.Elements(S + "autoFilter").Take(2).ToArray();
        var mode = _root.Element(S + "sheetPr")?.Attribute("filterMode");
        if (filters.Length > 1 || mode?.Value is not (null or "0" or "1" or "false" or "true"))
            return false;
        if (filters is not [var filter])
            return !IsTrue(mode);
        if (!filter.HasElements)
            return !IsTrue(mode) && ExcelPlainTable.IsInactiveFilter(filter);

        if (ExcelPlainAutoFilter.Read(filter, maxColumns) is not { } parsed ||
            IntersectsCalculatedRange(parsed.Range) ||
            !CanFilterRowVisibility(parsed.Range, allowHiddenBodyRows: true))
            return false;

        // A stored hidden flag has no provenance. Only accept the mask produced by these criteria.
        var matchers = parsed.Matchers();
        for (var index = parsed.Range.Start.Row + 1; index <= parsed.Range.End.Row; index++)
        {
            var hidden = _rows.TryGetValue(index, out var row) && IsTrue(row.Element.Attribute("hidden"));
            if (hidden != IsFilteredRow(index, matchers))
                return false;
        }
        active = parsed;
        return true;
    }

    internal bool SupportsAutoFilterRowVisibility =>
        !_root.Elements(S + "sheetPr").Skip(1).Any() &&
        !_root.Elements(S + "sheetFormatPr").Skip(1).Any() &&
        ExcelPlainTable.IsOff(_root.Element(S + "sheetFormatPr")?.Attribute("zeroHeight")) &&
        DefaultRowHeight != 0 && DefaultColumnWidth != 0;

    internal bool CanFilterRowVisibility(CellRange range, bool allowHiddenBodyRows = false)
    {
        if (!SupportsAutoFilterRowVisibility ||
            ColumnDimensions().Any(column => column.Min <= range.End.Column && column.Max >= range.Start.Column &&
                (column.Hidden || column.Width == 0)))
            return false;

        foreach (var (index, row) in _rows)
        {
            if (index > range.End.Row)
                break;
            if (index < range.Start.Row)
                continue;
            var hidden = row.Element.Attribute("hidden");
            if ((double?)row.Element.Attribute("ht") == 0 ||
                row.Element.Attribute("outlineLevel")?.Value is not (null or "0") ||
                !ExcelPlainTable.IsOff(row.Element.Attribute("collapsed")) ||
                hidden?.Value is not (null or "0" or "1" or "false" or "true") ||
                IsTrue(hidden) && (!allowHiddenBodyRows || index == range.Start.Row))
                return false;
        }
        return true;
    }

    internal bool[] AutoFilterRowMask(ExcelPlainAutoFilter filter)
    {
        var matchers = filter.Matchers();
        var mask = new bool[filter.Range.End.Row - filter.Range.Start.Row];
        for (var offset = 0; offset < mask.Length; offset++)
            mask[offset] = IsFilteredRow(filter.Range.Start.Row + offset + 1, matchers);
        return mask;
    }

    private bool IsFilteredRow(int row, (int Column, HashSet<string> Values, bool IncludeBlanks)[] matchers)
    {
        foreach (var (column, values, includeBlanks) in matchers)
        {
            var address = new CellAddress(row, column);
            var cell = Find(address);
            // Formula text and calculated results are outside the saved literal value list.
            if (cell?.Element(S + "f") is not null)
                return true;
            var value = cell is null ? ExcelCellValue.Blank : Scalar(cell);
            var matches = value.Type switch
            {
                ExcelCellType.Blank => includeBlanks,
                ExcelCellType.String or ExcelCellType.Number or ExcelCellType.Boolean =>
                    string.IsNullOrEmpty(value.RawValue) ? includeBlanks : values.Contains(value.RawValue),
                _ => false
            };
            if (!matches)
                return true;
        }
        return false;
    }

    private void ReapplyPlainAutoFilter(IReadOnlySet<CellAddress> changed)
    {
        if (PlainAutoFilter is not { } filter)
            return;
        var affected = changed.Where(address => address.Row > filter.Range.Start.Row &&
            filter.Range.Contains(address) && filter.Criteria.Any(criterion => criterion.Column == address.Column))
            .Select(address => address.Row).Distinct().ToArray();
        if (affected.Length == 0)
            return;
        var matchers = filter.Matchers();
        foreach (var index in affected)
        {
            var row = _rows[index].Element;
            var hidden = IsFilteredRow(index, matchers);
            if (hidden != IsTrue(row.Attribute("hidden")))
                row.SetAttributeValue("hidden", hidden ? "1" : null);
        }
    }
}
