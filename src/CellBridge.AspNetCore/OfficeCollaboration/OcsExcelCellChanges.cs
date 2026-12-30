using System.Globalization;
using System.Xml.Linq;
using CellBridge.Client.Excel;

namespace CellBridge.AspNetCore;

internal sealed record OcsExcelCellChange(string Address, string Type, string Value);

internal static class OcsExcelCellChanges
{
    private const int MaxChanges = 128;
    private static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XName Worksheet = S + "worksheet";
    private static readonly XName SheetProperties = S + "sheetPr";
    private static readonly XName SheetData = S + "sheetData";
    private static readonly XName Dimension = S + "dimension";
    private static readonly XName Row = S + "row";
    private static readonly XName Cell = S + "c";
    private static readonly XName Formula = S + "f";
    private static readonly XName Value = S + "v";
    private static readonly XName InlineString = S + "is";
    private static readonly XName Text = S + "t";
    private static readonly XName Extension = S + "extLst";
    private static readonly XName Space = XNamespace.Xml + "space";

    internal static IReadOnlyList<OcsExcelCellChange>? Compare(XElement before, XElement after)
    {
        if (before.Name != Worksheet || after.Name != Worksheet || !SameAttributes(before, after))
            return null;

        XElement? oldData = null, newData = null, oldDimension = null, newDimension = null;
        var oldNode = SkipLayout(before.FirstNode);
        var newNode = SkipLayout(after.FirstNode);
        var firstElement = true;
        var dimensionAllowed = true;
        while (oldNode is not null || newNode is not null)
        {
            if (oldNode is XElement { Name: var oldName } && oldName == Dimension ||
                newNode is XElement { Name: var newName } && newName == Dimension)
            {
                if (!dimensionAllowed)
                    return null;
                oldDimension = TakeElement(ref oldNode, Dimension);
                newDimension = TakeElement(ref newNode, Dimension);
                if (!ValidDimension(oldDimension) || !ValidDimension(newDimension))
                    return null;
                dimensionAllowed = false;
                continue;
            }

            if (oldNode is null || newNode is null)
                return null;
            if (oldNode is XElement oldElement)
            {
                if (oldElement.Name == SheetProperties && (!firstElement || !dimensionAllowed))
                    return null;
                dimensionAllowed = firstElement && oldElement.Name == SheetProperties;
                firstElement = false;
            }
            if (oldNode is XElement oldSheetData && oldSheetData.Name == SheetData)
            {
                if (oldData is not null || newNode is not XElement newSheetData || newSheetData.Name != SheetData ||
                    !SameAttributes(oldSheetData, newSheetData))
                    return null;
                oldData = oldSheetData;
                newData = newSheetData;
            }
            else if (oldNode is XText || !XNode.DeepEquals(oldNode, newNode))
            {
                return null;
            }
            oldNode = SkipLayout(oldNode.NextNode);
            newNode = SkipLayout(newNode.NextNode);
        }

        if (oldData is null || newData is null)
            return null;

        var changes = new List<OcsExcelCellChange>();
        var oldRows = new GridCursor(oldData);
        var newRows = new GridCursor(newData);
        var bounds = new SheetBounds();
        if (!oldRows.MoveNext() || !newRows.MoveNext())
            return null;
        while (oldRows.Current is not null || newRows.Current is not null)
        {
            var row = Math.Min(oldRows.Index, newRows.Index);
            var oldRow = oldRows.Index == row ? oldRows.Current : null;
            var newRow = newRows.Index == row ? newRows.Current : null;
            if (!CompareRow(oldRow, newRow, row, changes, ref bounds) ||
                oldRow is not null && !oldRows.MoveNext() || newRow is not null && !newRows.MoveNext())
                return null;
        }

        var oldReference = (string?)oldDimension?.Attribute("ref");
        var newReference = (string?)newDimension?.Attribute("ref");
        if (oldReference != newReference && (changes.Count == 0 || newReference != bounds.Range.ToString()))
            return null;
        return changes;
    }

    private static bool CompareRow(XElement? before, XElement? after, int row, List<OcsExcelCellChange> changes,
        ref SheetBounds bounds)
    {
        if (before is not null && after is not null
                ? !SameAttributes(before, after, "spans")
                : (before ?? after)!.Attributes().Any(attribute => attribute.Name != "r" && attribute.Name != "spans"))
            return false;

        var oldSpan = (string?)before?.Attribute("spans");
        var newSpan = (string?)after?.Attribute("spans");
        if (!ValidSpan(oldSpan) || !ValidSpan(newSpan))
            return false;

        var oldCells = new GridCursor(before, row);
        var newCells = new GridCursor(after, row);
        var previousCount = changes.Count;
        if (!oldCells.MoveNext() || !newCells.MoveNext())
            return false;
        while (oldCells.Current is not null || newCells.Current is not null)
        {
            var column = Math.Min(oldCells.Index, newCells.Index);
            var oldCell = oldCells.Index == column ? oldCells.Current : null;
            var newCell = newCells.Index == column ? newCells.Current : null;
            if (!CompareCell(oldCell, newCell, changes) ||
                oldCell is not null && !oldCells.MoveNext() || newCell is not null && !newCells.MoveNext())
                return false;
        }
        if (!XNode.DeepEquals(oldCells.RowExtension, newCells.RowExtension))
            return false;

        var rowChanged = changes.Count != previousCount;
        if ((before is null || after is null) && !rowChanged)
            return false;
        if (oldSpan != newSpan && (!rowChanged || newSpan != (newCells.First == 0 ? null :
                FormattableString.Invariant($"{newCells.First}:{newCells.Last}"))))
            return false;
        if (newCells.First != 0)
            bounds.Include(row, newCells.First, newCells.Last);
        return true;
    }

    private static bool CompareCell(XElement? before, XElement? after, List<OcsExcelCellChange> changes)
    {
        if (XNode.DeepEquals(before, after))
            return ValidUnchangedCell(before!);

        // A value edit invalidates cached formula results throughout the workbook.
        // Excel recalculates those cells itself. Only a removed cache is safe here.
        if (before?.Element(Formula) is { } formula && after is not null)
            return ValidUnchangedCell(before) && ValidUnchangedCell(after) &&
                SameAttributes(before, after, "t") && after.Attribute("t") is null &&
                before.Element(Value) is { HasElements: false, HasAttributes: false } && after.Element(Value) is null &&
                XNode.DeepEquals(formula, after.Element(Formula)) &&
                XNode.DeepEquals(before.Element(Extension), after.Element(Extension));

        var style = (string?)before?.Attribute("s");
        if (style != (string?)after?.Attribute("s") ||
            style is not null && !uint.TryParse(style, NumberStyles.None, CultureInfo.InvariantCulture, out _) ||
            !TryLiteral(before, out var oldType, out var oldValue) || !TryLiteral(after, out var newType, out var newValue) ||
            newType == "s")
            return false;

        if (oldType == newType && Equivalent(oldType, oldValue, newValue))
            return before is not null && after is not null;
        if (changes.Count == MaxChanges)
            return false;
        // The stream carries the replacement literal. The previous cell may
        // reference the unchanged shared string table, but the new one cannot.
        if (newType == "b") newValue = newValue is "1" or "true" ? "1" : "0";
        changes.Add(new OcsExcelCellChange((after ?? before)!.Attribute("r")!.Value, newType, newValue));
        return true;
    }

    private static bool Equivalent(string type, string before, string after) => before == after || type switch
    {
        "b" => (before is "1" or "true") == (after is "1" or "true"),
        "n" => TryNumber(before, out var oldNumber) && TryNumber(after, out var newNumber) && oldNumber == newNumber,
        _ => false,
    };

    private static bool TryLiteral(XElement? cell, out string type, out string value)
    {
        type = "blank";
        value = string.Empty;
        if (cell is null)
            return true;
        if (cell.Attributes().Any(attribute => attribute.Name != "r" && attribute.Name != "s" && attribute.Name != "t"))
            return false;

        var node = SkipLayout(cell.FirstNode);
        var declared = (string?)cell.Attribute("t");
        if (node is null)
            return declared is null or "n";
        if (node is not XElement content || SkipLayout(node.NextNode) is not null || content.HasAttributes)
            return false;

        if (declared == "inlineStr")
        {
            if (content.Name != InlineString || SkipLayout(content.FirstNode) is not XElement text || text.Name != Text ||
                SkipLayout(text.NextNode) is not null || text.Attributes().Any(attribute =>
                    attribute.Name != Space || attribute.Value is not ("default" or "preserve")))
                return false;
            type = "inlineStr";
            return TryText(text, out value);
        }

        if (content.Name != Value || !TryText(content, out value))
            return false;
        switch (declared)
        {
            case null or "n":
                if (value.Length == 0)
                    return true;
                type = "n";
                return TryNumber(value, out _);
            case "b":
                type = "b";
                return value is "0" or "1" or "false" or "true";
            case "s":
                type = "s";
                return int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out _);
            default:
                return false;
        }
    }

    private static bool TryNumber(string value, out double number) =>
        double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out number) && double.IsFinite(number);

    private static bool TryText(XElement element, out string value)
    {
        value = string.Empty;
        if (element.FirstNode is null)
            return true;
        if (element.FirstNode is not XText { NextNode: null } text || text is XCData)
            return false;
        value = text.Value;
        return true;
    }

    // Unchanged cells may contain formulas, rich text, or extensions. The cell-level
    // children still have to appear in schema order and cannot repeat or mix literal forms.
    private static bool ValidUnchangedCell(XElement cell)
    {
        var previous = 0;
        for (var node = SkipLayout(cell.FirstNode); node is not null; node = SkipLayout(node.NextNode))
        {
            if (node is not XElement element)
                return false;
            var name = element.Name;
            var position = name == Formula ? 1 : name == Value ? 2 : name == InlineString ? 3 : name == Extension ? 4 : 0;
            if (position <= previous || position == 3 && previous != 0)
                return false;
            previous = position;
        }
        return true;
    }

    private static XElement? TakeElement(ref XNode? node, XName name)
    {
        if (node is not XElement element || element.Name != name)
            return null;
        node = SkipLayout(node.NextNode);
        return element;
    }

    private static bool SameAttributes(XElement before, XElement after, XName? except = null)
    {
        var other = after.FirstAttribute;
        foreach (var attribute in before.Attributes())
        {
            if (attribute.Name == except)
                continue;
            if (other is not null && other.Name == except)
                other = other.NextAttribute;
            if (other is null || attribute.Name != other.Name || attribute.Value != other.Value)
                return false;
            other = other.NextAttribute;
        }
        return other is null || other.Name == except && other.NextAttribute is null;
    }

    private static bool ValidSpan(string? span)
    {
        if (span is null)
            return true;
        var separator = span.IndexOf(':');
        return separator >= 0 && TryIndex(span.AsSpan(0, separator), CellAddress.LastColumn, out var first) &&
            TryIndex(span.AsSpan(separator + 1), CellAddress.LastColumn, out var last) && first <= last;
    }

    private static bool ValidDimension(XElement? dimension)
    {
        if (dimension is null)
            return true;
        if (dimension.FirstAttribute is not { NextAttribute: null } reference || reference.Name != "ref" ||
            SkipLayout(dimension.FirstNode) is not null)
            return false;
        var text = reference.Value.AsSpan();
        var separator = text.IndexOf(':');
        return separator < 0 ? TryAddress(text, out _) :
            TryAddress(text[..separator], out var first) && TryAddress(text[(separator + 1)..], out var last) &&
            first.Row <= last.Row && first.Column <= last.Column;
    }

    private static bool TryAddress(ReadOnlySpan<char> text, out CellAddress address)
    {
        address = default;
        var column = 0;
        var offset = 0;
        while (offset < text.Length && text[offset] is >= 'A' and <= 'Z')
        {
            column = column * 26 + text[offset++] - 'A' + 1;
            if (column > CellAddress.LastColumn)
                return false;
        }
        if (column == 0 || !TryIndex(text[offset..], CellAddress.LastRow, out var row))
            return false;
        address = new CellAddress(row, column);
        return true;
    }

    private static bool TryIndex(ReadOnlySpan<char> text, int limit, out int index)
    {
        index = 0;
        return !text.IsEmpty && text[0] is >= '1' and <= '9' &&
            int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out index) && index <= limit;
    }

    private static XNode? SkipLayout(XNode? node)
    {
        while (node is XText text && node is not XCData && text.Value.AsSpan().IndexOfAnyExcept(" \t\r\n") < 0)
            node = node.NextNode;
        return node;
    }

    // Merge the already ordered rows or cells without indexing or sorting either tree.
    private struct GridCursor(XElement? parent, int row = 0)
    {
        private XNode? next = SkipLayout(parent?.FirstNode);
        internal XElement? Current { get; private set; }
        internal int Index => Current is null ? int.MaxValue : Last;
        internal int First { get; private set; }
        internal int Last { get; private set; }
        internal XElement? RowExtension { get; private set; }

        internal bool MoveNext()
        {
            Current = null;
            if (next is null)
                return true;
            if (next is not XElement element)
                return false;
            next = SkipLayout(element.NextNode);
            if (row != 0 && element.Name == Extension && next is null)
            {
                RowExtension = element;
                return true;
            }

            var reference = ((string?)element.Attribute("r")).AsSpan();
            int index;
            if (row == 0)
            {
                if (element.Name != Row || !TryIndex(reference, CellAddress.LastRow, out index))
                    return false;
            }
            else
            {
                if (element.Name != Cell || !TryAddress(reference, out var address) || address.Row != row)
                    return false;
                index = address.Column;
            }
            if (index <= Last)
                return false;
            if (First == 0)
                First = index;
            Last = index;
            Current = element;
            return true;
        }
    }

    private struct SheetBounds()
    {
        private int firstRow, lastRow, firstColumn = CellAddress.LastColumn, lastColumn;

        internal void Include(int row, int first, int last)
        {
            if (firstRow == 0)
                firstRow = row;
            lastRow = row;
            firstColumn = Math.Min(firstColumn, first);
            lastColumn = Math.Max(lastColumn, last);
        }

        internal readonly CellRange Range => firstRow == 0 ? new(new(1, 1), new(1, 1)) :
            new(new(firstRow, firstColumn), new(lastRow, lastColumn));
    }
}
