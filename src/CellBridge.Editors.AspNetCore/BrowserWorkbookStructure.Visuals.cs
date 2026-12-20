using System.Globalization;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using AxisShift = CellBridge.Editors.AspNetCore.BrowserWorkbookStructure.AxisShift;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookVisuals
{
    internal static void Shift(WorkbookPart book, WorksheetPart sheet, S.Worksheet worksheet, string sheetName, AxisShift shift)
    {
        ShiftRules(worksheet, shift);
        ShiftCharts(book, sheet, worksheet, sheetName, shift);
    }

    private static void ShiftRules(S.Worksheet sheet, AxisShift shift)
    {
        foreach (var group in sheet.Elements<S.ConditionalFormatting>().ToArray())
        {
            if (group.Pivot?.Value == true || group.MCAttributes is not null || group.ExtendedAttributes.Any() ||
                group.SequenceOfReferences?.Items is not { Count: > 0 } references ||
                !group.HasChildren || group.ChildElements.Any(child => child is not S.ConditionalFormattingRule rule ||
                    !IsValueRule(rule)))
                throw UnsupportedVisual("conditional formatting with unsupported dependencies");

            var moved = new List<string>(references.Count);
            var changed = false;
            foreach (var reference in references)
            {
                if (!ExcelPlainTable.TryRange(reference.Value, out var range))
                    throw UnsupportedVisual("conditional formatting with invalid ranges");
                var mapped = shift.Map(range);
                changed |= mapped != range;
                if (mapped is { } remaining)
                    moved.Add(mapped == range ? reference.Value! : remaining.ToString());
            }

            if (moved.Count == 0)
                group.Remove();
            else if (changed)
                group.SequenceOfReferences = new ListValue<StringValue> { InnerText = string.Join(' ', moved) };
        }
    }

    private static bool IsValueRule(S.ConditionalFormattingRule rule)
    {
        if (rule.MCAttributes is not null || rule.ExtendedAttributes.Any() ||
            rule.Descendants().Any(child => child.MCAttributes is not null || child.ExtendedAttributes.Any()))
            return false;

        if (rule.Type?.Value == S.ConditionalFormatValues.CellIs)
        {
            var count = rule.Operator?.InnerText switch
            {
                "between" or "notBetween" => 2,
                "equal" or "notEqual" or "lessThan" or "lessThanOrEqual" or "greaterThan" or "greaterThanOrEqual" => 1,
                _ => 0
            };
            return count > 0 && rule.ChildElements.Count == count &&
                rule.ChildElements.All(child => child is S.Formula formula && IsLiteral(formula.Text));
        }

        return rule.ChildElements.ToArray() switch
        {
            [S.ColorScale scale] when rule.Type?.Value == S.ConditionalFormatValues.ColorScale =>
                scale.ChildElements.ToArray() is [S.ConditionalFormatValueObject min, S.ConditionalFormatValueObject max,
                    S.Color, S.Color] && IsMinMax(min, max),
            [S.DataBar bar] when rule.Type?.Value == S.ConditionalFormatValues.DataBar =>
                bar.ChildElements.ToArray() is [S.ConditionalFormatValueObject min, S.ConditionalFormatValueObject max,
                    S.Color] && IsMinMax(min, max),
            _ => false
        };

        static bool IsLiteral(string text)
        {
            var literal = text.AsSpan().Trim();
            if (literal.StartsWith("="))
                literal = literal[1..];
            return double.TryParse(literal, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) &&
                double.IsFinite(number);
        }

        static bool IsMinMax(S.ConditionalFormatValueObject min, S.ConditionalFormatValueObject max) =>
            min.Type?.Value == S.ConditionalFormatValueObjectValues.Min && min.Val is null && !min.HasChildren &&
            max.Type?.Value == S.ConditionalFormatValueObjectValues.Max && max.Val is null && !max.HasChildren;
    }

    private static void ShiftCharts(WorkbookPart book, WorksheetPart sheet, S.Worksheet worksheet, string sheetName, AxisShift shift)
    {
        var (drawingPart, drawing) = ReadDrawing(sheet, worksheet);
        if (drawingPart is null)
            return;

        var anchors = drawing.Elements().Take(BrowserWorkbookCharts.MaxCharts + 1).ToArray();
        if (anchors.Length > BrowserWorkbookCharts.MaxCharts || drawingPart.Parts.Count() != anchors.Length ||
            sheet.Parts.Count(pair => pair.OpenXmlPart is DrawingsPart) != 1 ||
            !OnlyInternalParts(drawingPart) || drawing.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
            ChartNodes(drawing).Any(node => node is not XElement))
            throw UnsupportedVisual("complex worksheet drawings");

        var sheetReference = "'" + sheetName.Replace("'", "''", StringComparison.Ordinal) + "'!";
        var shared = new Lazy<S.SharedStringItem[]>(() =>
            book.SharedStringTablePart?.SharedStringTable?.Elements<S.SharedStringItem>().ToArray() ?? []);
        var seen = new HashSet<ChartPart>();
        var ids = new HashSet<uint>();
        var drawingChanged = false;
        foreach (var anchor in anchors)
        {
            var frame = anchor.Element(Xdr + "graphicFrame");
            var reference = frame?.Element(A + "graphic")?.Element(A + "graphicData")?.Element(C + "chart");
            var relationship = (string?)reference?.Attribute(R + "id");
            if (relationship is null || !drawingPart.TryGetPartById(relationship, out var related) ||
                related is not ChartPart chartPart || !seen.Add(chartPart) ||
                chartPart.GetParentParts().Take(2).Count() != 1 || chartPart.Parts.Any() || !OnlyInternalParts(chartPart) ||
                !uint.TryParse((string?)frame?.Element(Xdr + "nvGraphicFramePr")?.Element(Xdr + "cNvPr")?.Attribute("id"),
                    NumberStyles.None, CultureInfo.InvariantCulture, out var id) || id == 0 || !ids.Add(id))
                throw UnsupportedVisual("drawings with shared or unsupported objects");

            var from = ReadChartMarker(anchor.Element(Xdr + "from"));
            var to = ReadChartMarker(anchor.Element(Xdr + "to"));
            if (from.Row >= to.Row || from.Column >= to.Column ||
                !SameChartMarkup(anchor, ChartAnchor(relationship, id, from, to)))
                throw UnsupportedVisual("unsupported drawing anchors");

            var start = ShiftChartMarker(from, shift);
            var end = ShiftChartMarker(to, shift);
            if (start.Row >= end.Row || start.Column >= end.Column)
                throw UnsupportedVisual("an edit that collapses a chart anchor");
            if (start != from || end != to)
            {
                anchor.Element(Xdr + "from")!.ReplaceWith(Marker("from", start));
                anchor.Element(Xdr + "to")!.ReplaceWith(Marker("to", end));
                drawingChanged = true;
            }

            ShiftChart(chartPart, worksheet, shared, sheetReference, shift);
        }
        if (drawingChanged)
            SavePart(drawingPart, drawing);

        static bool OnlyInternalParts(OpenXmlPart part) =>
            !part.ExternalRelationships.Any() && !part.HyperlinkRelationships.Any() && !part.DataPartReferenceRelationships.Any();
    }

    private static DrawingCell ReadChartMarker(XElement? marker)
    {
        var grid = BrowserWorkbook.Grid.End;
        if (!int.TryParse((string?)marker?.Element(Xdr + "row"), NumberStyles.None, CultureInfo.InvariantCulture, out var row) ||
            !int.TryParse((string?)marker?.Element(Xdr + "col"), NumberStyles.None, CultureInfo.InvariantCulture, out var column) ||
            row < 0 || row > grid.Row || column < 0 || column > grid.Column)
            throw UnsupportedVisual("chart anchors outside the browser grid");
        return new(row, column);
    }

    private static DrawingCell ShiftChartMarker(DrawingCell marker, AxisShift shift)
    {
        // Drawing markers are zero-based cell boundaries. Deleting the cell at a boundary leaves
        // the boundary at the start of the next cell, which now occupies the deleted position.
        var position = shift.Rows ? marker.Row : marker.Column;
        var mapped = (shift.MapPoint(position + 1) ?? position + 1) - 1;
        var grid = BrowserWorkbook.Grid.End;
        if (mapped > (shift.Rows ? grid.Row : grid.Column))
            throw UnsupportedVisual("an edit that moves a chart outside the browser grid");
        return shift.Rows ? marker with { Row = mapped } : marker with { Column = mapped };
    }

    private sealed record ShiftedChartReference(XElement Element, CellRange Range, string Type, bool Single);

    private static void ShiftChart(ChartPart part, S.Worksheet sheet, Lazy<S.SharedStringItem[]> shared,
        string sheetReference, AxisShift shift)
    {
        var root = ReadPart(part, C + "chartSpace");
        var chart = root.Element(C + "chart");
        var title = BrowserWorkbookCharts.ReadTitle(chart?.Element(C + "title")?.Element(C + "tx"));
        var plot = chart?.Element(C + "plotArea");
        var body = plot?.Elements().FirstOrDefault(element => element.Name.Namespace == C &&
            element.Name.LocalName is "barChart" or "lineChart" or "pieChart");
        var series = body?.Elements(C + "ser").Take(BrowserWorkbookCharts.MaxSeries + 1).ToArray();
        if (title is null || series is not { Length: > 0 and <= BrowserWorkbookCharts.MaxSeries } ||
            body!.Name == C + "pieChart" && series.Length != 1)
            throw UnsupportedVisual("unsupported chart types or titles");

        var type = body.Name.LocalName switch { "barChart" => "column", "lineChart" => "line", _ => "pie" };
        var expectedSeries = new List<XElement>(series.Length);
        var references = new List<ShiftedChartReference>(series.Length * 3);
        for (var index = 0; index < series.Length; index++)
        {
            var item = series[index];
            var header = ReadShiftedReference(item.Element(C + "tx"), "str", single: true, sheetReference, shift);
            var categories = ReadShiftedReference(item.Element(C + "cat"), "str", single: false, sheetReference, shift);
            var values = ReadShiftedReference(item.Element(C + "val"), "num", single: false, sheetReference, shift);
            if (categories.Range.Start.Row != values.Range.Start.Row || categories.Range.End.Row != values.Range.End.Row ||
                header.Range.Start.Column != values.Range.Start.Column || header.Range.Start.Row >= values.Range.Start.Row)
                throw UnsupportedVisual("charts with mismatched source ranges");

            references.AddRange([header, categories, values]);
            expectedSeries.Add(new XElement(C + "ser", Valued("idx", index), Valued("order", index),
                new XElement(C + "tx", header.Element), new XElement(C + "cat", categories.Element),
                new XElement(C + "val", values.Element)));
        }
        // The authoring template accounts for every reference in the chart. Extra markup
        // can carry its own sources and must be handled before the chart can be shifted.
        var expected = ChartXml(type, title, expectedSeries);
        // The title and legend may omit the optional overlay flag. It carries no references.
        foreach (var overlay in expected.Descendants(C + "overlay").ToArray())
            if (chart!.Element(overlay.Parent!.Name)?.Element(C + "overlay") is null)
                overlay.Remove();
        if (!SameChartMarkup(root, expected))
            throw UnsupportedVisual("charts with unsupported markup");

        var start = new CellAddress(references.Min(reference => reference.Range.Start.Row),
            references.Min(reference => reference.Range.Start.Column));
        var end = new CellAddress(references.Max(reference => reference.Range.End.Row),
            references.Max(reference => reference.Range.End.Column));
        var cells = ReadChartCells(sheet, new(start, end));
        var changed = false;
        foreach (var reference in references)
        {
            var formula = ChartSourceFormula(sheetReference, reference.Range, reference.Single);
            var points = reference.Range.Enumerate(BrowserWorkbookCharts.MaxPoints).Select(address =>
            {
                var cell = cells.GetValueOrDefault(address);
                // The structure edit invalidates cached formula values. Excel recalculates on open.
                if (cell?.CellFormula is not null)
                    return null;
                var source = ReadChartCell(cell, shared);
                return reference.Type == "num" ? ChartNumber(source) : ChartLabel(source);
            }).ToArray();
            var updated = Reference(reference.Type, formula, points);
            if (!SameChartMarkup(reference.Element, updated))
            {
                reference.Element.ReplaceWith(updated);
                changed = true;
            }
        }
        if (changed)
            SavePart(part, root);
    }

    private static ShiftedChartReference ReadShiftedReference(XElement? source, string type, bool single,
        string sheetReference, AxisShift shift)
    {
        var reference = source?.Element(C + (type + "Ref"));
        var formula = (string?)reference?.Element(C + "f");
        if (formula is null || !formula.StartsWith(sheetReference, StringComparison.Ordinal) ||
            !ExcelPlainTable.TryRange(formula[sheetReference.Length..], out var original) ||
            !IsChartRange(original, single) || formula != ChartSourceFormula(sheetReference, original, single))
            throw UnsupportedVisual("charts without basic same-sheet source references");

        var cache = reference!.Element(C + (type + "Cache"));
        var count = original.End.Row - original.Start.Row + 1;
        var seen = new bool[count];
        var indexedPoints = new List<XElement>(count);
        foreach (var point in cache?.Elements(C + "pt") ?? [])
        {
            var value = (string?)point.Element(C + "v");
            if (!int.TryParse((string?)point.Attribute("idx"), NumberStyles.None, CultureInfo.InvariantCulture, out var index) ||
                index < 0 || index >= count || seen[index] ||
                value is not { Length: <= BrowserWorkbookCharts.MaxLabel } ||
                !SameChartMarkup(point, new XElement(C + "pt", new XAttribute("idx", index), new XElement(C + "v", value))))
                throw UnsupportedVisual("charts with unsupported caches");
            seen[index] = true;
            indexedPoints.Add(point);
        }
        var expected = Reference(type, formula, new string?[count]);
        expected.Element(C + (type + "Cache"))!.Add(indexedPoints);
        if (!SameChartMarkup(reference, expected))
            throw UnsupportedVisual("charts with unsupported caches");

        if (shift.Map(original) is not { } moved || !IsChartRange(moved, single))
            throw UnsupportedVisual("an edit that removes a chart source or exceeds the browser chart limits");
        return new(reference, moved, type, single);

        static bool IsChartRange(CellRange range, bool single) =>
            range.Start.Column == range.End.Column && (!single || range.Start.Row == range.End.Row) &&
            range.End.Row - range.Start.Row < BrowserWorkbookCharts.MaxPoints &&
            BrowserWorkbook.Grid.Contains(range.Start) && BrowserWorkbook.Grid.Contains(range.End);
    }

    private static string ChartSourceFormula(string sheetReference, CellRange range, bool single) =>
        sheetReference + Absolute(range.Start) + (single ? "" : ":" + Absolute(range.End));

    private static bool SameChartMarkup(XElement actual, XElement expected)
    {
        var attributes = actual.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration);
        if (actual.Name != expected.Name ||
            attributes.Count() != expected.Attributes().Count(attribute => !attribute.IsNamespaceDeclaration) ||
            attributes.Any(attribute => expected.Attribute(attribute.Name)?.Value != attribute.Value))
            return false;

        using var nodes = ChartNodes(actual).GetEnumerator();
        foreach (var expectedNode in ChartNodes(expected))
        {
            if (!nodes.MoveNext())
                return false;
            var actualNode = nodes.Current;
            if (expectedNode is XElement expectedChild
                ? actualNode is not XElement actualChild || !SameChartMarkup(actualChild, expectedChild)
                : !XNode.DeepEquals(actualNode, expectedNode))
                return false;
        }
        return !nodes.MoveNext();
    }

    private static IEnumerable<XNode> ChartNodes(XElement element) =>
        element.Nodes().Where(node => !element.HasElements || node is not XText text ||
            !string.IsNullOrWhiteSpace(text.Value));

    private static InvalidDataException UnsupportedVisual(string feature) =>
        new($"Open this workbook in Excel to edit {feature} safely.");
}
