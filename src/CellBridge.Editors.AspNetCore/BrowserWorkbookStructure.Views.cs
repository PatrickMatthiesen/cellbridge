using CellBridge.Client.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookStructure
{
    private static void ShiftFrozenViews(Worksheet sheet, AxisShift shift)
    {
        foreach (var pane in sheet.Descendants<Pane>())
        {
            if (pane.Parent is not SheetView view || view.Parent is not SheetViews views || views.Parent != sheet ||
                view.ChildElements.Any(child => child is not (Pane or Selection)) ||
                view.Elements<Pane>().Skip(1).Any() || view.RightToLeft?.Value == true ||
                pane.State?.Value is not { } state || state != PaneStateValues.Frozen && state != PaneStateValues.FrozenSplit ||
                pane.ExtendedAttributes.Any() || pane.MCAttributes is not null)
                throw Unsupported("split panes or unsupported frozen worksheet views");

            var columns = ReadFrozenCount(pane.HorizontalSplit?.Value, CellAddress.LastColumn);
            var rows = ReadFrozenCount(pane.VerticalSplit?.Value, CellAddress.LastRow);
            if (rows == 0 && columns == 0)
                throw Unsupported("an empty frozen pane");

            var origin = ReadViewCell(pane.TopLeftCell?.Value);
            if (origin.Row <= rows || origin.Column <= columns)
                throw Unsupported("a frozen pane whose scroll position is inside the frozen cells");
            var frozen = shift.Rows ? rows : columns;
            var movedFrozen = frozen + (shift.Index <= frozen ? shift.Insert ? 1 : -1 : 0);
            if (frozen > 0 && (movedFrozen == 0 || movedFrozen == AxisLimit(shift)))
                throw Unsupported("an edit that removes a frozen axis or leaves no room to scroll");
            if (movedFrozen != frozen)
            {
                if (shift.Rows)
                    pane.VerticalSplit = movedFrozen;
                else
                    pane.HorizontalSplit = movedFrozen;
            }

            var movedOrigin = MoveViewCell(origin, shift);
            if (movedOrigin != origin)
                pane.TopLeftCell = movedOrigin.ToString();
            if (view.TopLeftCell?.Value is { } viewOrigin)
                view.TopLeftCell = MoveViewCell(ReadViewCell(viewOrigin), shift).ToString();

            foreach (var selection in view.Elements<Selection>())
                ShiftFrozenSelection(selection, shift, frozen);
        }
    }

    private static int ReadFrozenCount(double? count, int limit)
    {
        var value = count.GetValueOrDefault();
        if (!double.IsFinite(value) || value != Math.Truncate(value) || value < 0 || value >= limit)
            throw Unsupported("invalid frozen row or column counts");
        return (int)value;
    }

    private static void ShiftFrozenSelection(Selection selection, AxisShift shift, int frozen)
    {
        if (selection.ExtendedAttributes.Any() || selection.MCAttributes is not null)
            throw Unsupported("frozen panes with unsupported selection metadata");

        CellAddress? active = null;
        if (selection.ActiveCell?.Value is { } text)
        {
            var address = ReadViewCell(text);
            // Removing the last frozen cell under the cursor leaves the previous cell in that pane.
            active = !shift.Insert && shift.Index == frozen && shift.Coordinate(address) == frozen
                ? shift.WithCoordinate(address, frozen - 1)
                : MoveViewCell(address, shift);
        }
        if (selection.SequenceOfReferences?.Items is { Count: > 0 } references)
        {
            var moved = new List<CellRange>(references.Count);
            var activeIndex = selection.ActiveCellId?.Value ?? 0;
            int? movedIndex = null;
            var index = -1;
            foreach (var reference in references)
            {
                index++;
                var range = ReadRange(reference.Value);
                var bounds = shift.Map(shift.Coordinate(range.Start), shift.Coordinate(range.End), clipAtGridEdge: true);
                if (bounds is not { } remaining)
                    continue;
                if (index == activeIndex)
                    movedIndex = moved.Count;
                moved.Add(new CellRange(shift.WithCoordinate(range.Start, remaining.First),
                    shift.WithCoordinate(range.End, remaining.Last)));
            }

            if (moved.Count == 0 && active is { } previous)
                moved.Add(new CellRange(previous, previous));
            if (active is { } cell && moved.Count > 0)
            {
                if (movedIndex is not { } current || !moved[current].Contains(cell))
                    movedIndex = moved.FindIndex(range => range.Contains(cell));
                if (movedIndex < 0)
                {
                    movedIndex = 0;
                    active = moved[0].Start;
                }
            }
            selection.ActiveCellId = movedIndex is > 0 ? (uint)movedIndex.Value : null;
            selection.SequenceOfReferences = moved.Count > 0
                ? new ListValue<StringValue> { InnerText = string.Join(' ', moved) }
                : null;
        }

        if (active is { } remainingActive)
            selection.ActiveCell = remainingActive.ToString();
    }

    private static CellAddress ReadViewCell(string? text) =>
        text?.Contains(':') == false && ExcelPlainTable.TryRange(text, out var address)
            ? address.Start
            : throw Unsupported("a worksheet view with an invalid cell address");

    private static CellAddress MoveViewCell(CellAddress address, AxisShift shift)
    {
        var coordinate = shift.Coordinate(address);
        if (shift.Insert && coordinate == AxisLimit(shift))
            return address;
        // On deletion the next cell takes the scroll position or active cell's place.
        return shift.WithCoordinate(address, shift.MapPoint(coordinate) ?? coordinate);
    }

    private static int AxisLimit(AxisShift shift) => shift.Rows ? CellAddress.LastRow : CellAddress.LastColumn;
}
