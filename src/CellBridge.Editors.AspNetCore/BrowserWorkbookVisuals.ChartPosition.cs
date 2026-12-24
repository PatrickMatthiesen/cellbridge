using System.Globalization;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml.Packaging;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookVisuals
{
    private static void PositionChart(WorksheetPart sheet, S.Worksheet worksheet, string? id, string? title, CellRange range)
    {
        if (range.End.Column - range.Start.Column < 1 || range.End.Row - range.Start.Row < 2)
            throw new InvalidDataException("A chart position needs at least two columns and three rows.");

        var (part, drawing, match, _) = FindChart(sheet, worksheet, id, title);
        // The last occupied cell is inclusive. The end marker is the next cell boundary.
        match.Anchor.Element(Xdr + "from")!.ReplaceWith(Marker("from", new(range.Start.Row - 1, range.Start.Column - 1)));
        match.Anchor.Element(Xdr + "to")!.ReplaceWith(Marker("to", new(range.End.Row, range.End.Column)));
        SavePart(part, drawing);
    }

    private static string? ChartIdentifier(DrawingsPart drawing, XElement reference)
    {
        var frame = reference.Parent?.Parent?.Parent;
        return frame?.Name == Xdr + "graphicFrame" &&
            frame.Element(Xdr + "nvGraphicFramePr")?.Element(Xdr + "cNvPr") is { } properties &&
            DrawingObjectId(properties) is > 0 and var id &&
            (string?)reference.Attribute(R + "id") is { Length: > 0 and <= 128 } relationship &&
            drawing.Uri.OriginalString is { Length: <= 256 } path
            ? $"{path}#{id.ToString(CultureInfo.InvariantCulture)}:{relationship}"
            : null;
    }

    internal static string? EditableChartId(DrawingsPart part, XElement drawing, XElement anchor, XElement reference,
        ChartPart chart)
    {
        if (anchor.Name != Xdr + "twoCellAnchor" ||
            (string?)anchor.Attribute("editAs") is not (null or "twoCell" or "oneCell" or "absolute") ||
            !HasChildren(anchor, Xdr + "from", Xdr + "to", Xdr + "graphicFrame", Xdr + "clientData") ||
            anchor.Descendants(C + "chart").Take(2).Count() != 1 ||
            chart.GetParentParts().Take(2).Count() != 1 ||
            part.Parts.Count(pair => pair.OpenXmlPart == chart) != 1 ||
            (string?)reference.Attribute(R + "id") is not { } relationship ||
            drawing.Descendants().Attributes().Count(attribute => attribute.Name.Namespace == R &&
                attribute.Value == relationship) != 1)
            return null;

        var frame = anchor.Element(Xdr + "graphicFrame")!;
        var properties = frame.Element(Xdr + "nvGraphicFramePr");
        var graphic = frame.Element(A + "graphic");
        var data = graphic?.Element(A + "graphicData");
        if (!HasChildren(frame, Xdr + "nvGraphicFramePr", Xdr + "xfrm", A + "graphic") ||
            properties is null || !HasChildren(properties, Xdr + "cNvPr", Xdr + "cNvGraphicFramePr") ||
            graphic is null || !HasChildren(graphic, A + "graphicData") ||
            data is null || (string?)data.Attribute("uri") != C.NamespaceName || !HasChildren(data, C + "chart") ||
            data.Element(C + "chart") != reference)
            return null;

        var identity = properties.Element(Xdr + "cNvPr")!;
        var id = DrawingObjectId(identity);
        if (!IsOff(identity, "hidden") || id == 0 || drawing.Descendants(Xdr + "cNvPr")
            .Count(node => DrawingObjectId(node) == id) != 1 ||
            properties.Descendants(A + "graphicFrameLocks").Any(locks => !IsOff(locks, "noSelect") ||
                !IsOff(locks, "noMove") || !IsOff(locks, "noResize") || !IsOff(locks, "noChangeAspect")))
            return null;

        return PositionMarker(anchor.Element(Xdr + "from")!) is { } start &&
            PositionMarker(anchor.Element(Xdr + "to")!) is { } end &&
            start.Column.CompareTo(end.Column) < 0 && start.Row.CompareTo(end.Row) < 0
            ? ChartIdentifier(part, reference) : null;
    }

    private static ((int Cell, int Offset) Row, (int Cell, int Offset) Column)? PositionMarker(XElement marker)
    {
        if (!HasChildren(marker, Xdr + "col", Xdr + "colOff", Xdr + "row", Xdr + "rowOff") ||
            !ReadPositionCoordinate(marker, "row", BrowserWorkbook.Grid.End.Row, out var row) ||
            !ReadPositionCoordinate(marker, "col", BrowserWorkbook.Grid.End.Column, out var column))
            return null;
        return (row, column);
    }

    private static bool ReadPositionCoordinate(XElement marker, string name, int maximum, out (int Cell, int Offset) value)
    {
        value = default;
        var cell = marker.Element(Xdr + name)!;
        var offset = marker.Element(Xdr + (name + "Off"))!;
        return !cell.HasElements && !offset.HasElements &&
            int.TryParse(cell.Value, NumberStyles.None, CultureInfo.InvariantCulture, out value.Cell) &&
            int.TryParse(offset.Value, NumberStyles.None, CultureInfo.InvariantCulture, out value.Offset) &&
            (value.Cell < maximum || value.Cell == maximum && value.Offset == 0);
    }

    private static bool HasChildren(XElement element, params XName[] children) =>
        element.Elements().Select(child => child.Name).SequenceEqual(children);

    private static bool IsOff(XElement element, string attribute) =>
        (string?)element.Attribute(attribute) is null or "0" or "false";

    private static uint DrawingObjectId(XElement element) =>
        uint.TryParse((string?)element.Attribute("id"), NumberStyles.None, CultureInfo.InvariantCulture, out var id) ? id : 0;
}
