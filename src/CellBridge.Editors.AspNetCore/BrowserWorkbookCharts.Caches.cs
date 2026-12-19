using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using CellBridge.Client;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookCharts
{
    private static readonly XName AlternateContent =
        XName.Get("AlternateContent", "http://schemas.openxmlformats.org/markup-compatibility/2006");

    internal static void RefreshCaches(ExcelPackage workbook, BrowserFormula.WorkbookCalculator calculator)
    {
        var visible = workbook.VisibleWorksheets(128);
        var owners = visible.Where(sheet => workbook.Sheet(sheet.SheetId).HasDrawing).ToArray();
        if (owners.Length == 0)
            return;

        var sheets = visible.ToDictionary(sheet => sheet.Name, StringComparer.OrdinalIgnoreCase);
        var budget = new PackageMemoryBudget(16 * 1024 * 1024);
        var remainingCharts = MaxDistinctChartParts;
        var remainingPoints = 4096;
        try
        {
            if (workbook.TypedWorkbook() is not { } book)
                return;

            foreach (var owner in owners)
            {
                if (workbook.TypedWorksheet(book, owner.SheetId) is not { } worksheet ||
                    ReadPart(worksheet, S + "worksheet", BrowserWorkbook.Limits.MaxPartBytes)?.Root is not { } sheetRoot ||
                    OnlyChild(sheetRoot, S + "drawing") is not { } drawingRef ||
                    UniqueRelated<DrawingsPart>(worksheet, drawingRef) is not { } drawing ||
                    ReadPart(drawing, Xdr + "wsDr", MaxDrawingPartBytes)?.Root is not { } drawingRoot)
                    continue;

                var anchors = drawingRoot.Elements().Take(MaxAnchorsPerDrawing + 1).ToArray();
                if (anchors.Length > MaxAnchorsPerDrawing)
                    continue;

                var referenceCounts = drawingRoot.Descendants(C + "chart")
                    .Select(reference => (string?)reference.Attribute(R + "id"))
                    .OfType<string>().CountBy(id => id).ToDictionary();
                foreach (var anchor in anchors)
                {
                    if (anchor.Name != Xdr + "twoCellAnchor" ||
                        ReadAnchor(OnlyChild(anchor, Xdr + "from")) is not { } start ||
                        ReadAnchor(OnlyChild(anchor, Xdr + "to")) is not { } end ||
                        start.Row > end.Row || start.Column > end.Column ||
                        OnlyChild(anchor, Xdr + "graphicFrame") is not { } frame ||
                        ExcelPackage.IsTrue(frame.Element(Xdr + "nvGraphicFramePr")?.Element(Xdr + "cNvPr")?.Attribute("hidden")) ||
                        OnlyChild(OnlyChild(OnlyChild(frame, A + "graphic"), A + "graphicData"), C + "chart") is not { } reference ||
                        (string?)reference.Attribute(R + "id") is not { Length: > 0 and <= 128 } id ||
                        referenceCounts.GetValueOrDefault(id) != 1 ||
                        UniqueRelated<ChartPart>(drawing, reference) is not { } part)
                        continue;

                    if (remainingCharts-- == 0 || remainingPoints == 0)
                        return;
                    if (ReadPart(part, C + "chartSpace", MaxDrawingPartBytes) is { } chart &&
                        RefreshChartCaches(chart.Root!, owner, sheets, workbook, calculator, ref remainingPoints))
                        workbook.ReplaceExistingPart(PartPath(part), chart);
                }
            }
        }
        catch (Exception error) when (error is InvalidDataException or IOException or XmlException
            or ArgumentException or FormatException or InvalidOperationException or NotSupportedException or OpenXmlPackageException)
        {
            // Optional chart markup cannot prevent saving supported cell edits.
        }

        XDocument? ReadPart(OpenXmlPart part, XName root, long maximumBytes)
        {
            var path = PartPath(part);
            if (path.Length > 256)
                return null;
            try
            {
                var xml = workbook.ReadExistingPart(path, maximumBytes, budget);
                return xml?.Root?.Name == root ? xml : null;
            }
            catch (XmlException)
            {
                return null;
            }
        }
    }

    private static T? UniqueRelated<T>(OpenXmlPart source, XElement reference) where T : OpenXmlPart =>
        Related<T>(source, reference) is { } part &&
        part.GetParentParts().Take(2).Count() == 1 &&
        source.Parts.Where(pair => pair.OpenXmlPart == part).Take(2).Count() == 1 ? part : null;

    private static XElement? OnlyChild(XElement? parent, XName name) =>
        parent?.Elements(name).Take(2).ToArray() is [var child] ? child : null;

    private static bool RefreshChartCaches(XElement root, ExcelSheet owner, IReadOnlyDictionary<string, ExcelSheet> sheets,
        ExcelPackage workbook, BrowserFormula.WorkbookCalculator calculator, ref int remainingPoints)
    {
        var chart = OnlyChild(root, C + "chart");
        var plot = OnlyChild(chart, C + "plotArea");
        if (plot is null || SupportedBody(plot) is not { } body ||
            root.Element(C + "externalData") is not null || root.Element(C + "pivotSource") is not null ||
            root.Descendants(AlternateContent).Any(element => !element.Ancestors(C + "ext").Any()))
            return false;

        var series = body.Elements(C + "ser").Take(MaxSeries + 1).ToArray();
        if (series.Length is 0 or > MaxSeries ||
            !HasInternalReference(OnlyChild(chart, C + "title")?.Element(C + "tx")))
            return false;

        var changes = new List<(XElement Count, XElement? Point, int Index, double? Value)>();
        foreach (var item in series)
        {
            var source = OnlyChild(item, C + "val");
            if (source is null || !HasInternalReference(item.Element(C + "cat")) || !HasInternalReference(item.Element(C + "tx")) ||
                source.Elements().Take(2).ToArray() is not [var reference])
                return false;
            if (reference.Name == C + "numLit" && ReadPoints(source, allowText: false) is not null)
                continue;
            if (reference.Name != C + "numRef" || OnlyChild(reference, C + "f") is null ||
                ReadReference(source, allowText: false) is not { Range: { } range } binding ||
                !sheets.TryGetValue(binding.Sheet ?? owner.Name, out var sheet) ||
                OnlyChild(reference, C + "numCache") is not { } cache ||
                OnlyChild(cache, C + "ptCount") is not { } count ||
                !Index((string?)count.Attribute("val"), out var length) ||
                length != PointCount(range) || length > remainingPoints)
                return false;

            var points = new XElement?[length];
            foreach (var point in cache.Elements(C + "pt"))
            {
                if (!Index((string?)point.Attribute("idx"), out var index) || index >= length || points[index] is not null ||
                    OnlyChild(point, C + "v")?.FirstNode is not XText text || text.NextNode is not null ||
                    text.Value.Length > MaxLabel || Number(text.Value) is null)
                    return false;
                points[index] = point;
            }

            remainingPoints -= length;
            var worksheet = workbook.Sheet(sheet.SheetId);
            var position = 0;
            foreach (var address in range.Enumerate(MaxPoints))
            {
                if (worksheet.IsCalculatedCell(address))
                    return false;
                var cell = worksheet.Value(address);
                var raw = cell.RawValue;
                if (cell.Type == ExcelCellType.Formula)
                {
                    if (calculator.Calculate(sheet.SheetId, address, raw).Result is not { } result)
                        return false;
                    cell = result;
                    raw = BrowserFormula.Display(result);
                }

                var point = points[position];
                double? number = null;
                if (cell.Type != ExcelCellType.Blank && cell is not { Type: ExcelCellType.String, RawValue: "" })
                {
                    if (cell.Type != ExcelCellType.Number || raw is not { Length: <= MaxLabel } ||
                        Number(raw) is not { } parsed)
                        return false;
                    number = parsed;
                }
                if (number != Number(point?.Element(C + "v")?.Value))
                {
                    // Removing a blank must not discard extra markup attached to a saved point.
                    if (number is null && point is not null && !CanRemovePoint(point))
                        return false;
                    changes.Add((count, point, position, number));
                }
                position++;
            }
        }

        // Stage every series before touching the XML so a chart with an unresolved series stays intact.
        foreach (var (count, point, index, number) in changes)
        {
            if (number is null)
                point!.Remove();
            else if (point is not null)
                ((XText)point.Element(C + "v")!.FirstNode!).Value = number.Value.ToString("R", CultureInfo.InvariantCulture);
            else
            {
                var previous = count.ElementsAfterSelf(C + "pt").LastOrDefault() ?? count;
                previous.AddAfterSelf(new XElement(C + "pt", new XAttribute("idx", index),
                    new XElement(C + "v", number.Value.ToString("R", CultureInfo.InvariantCulture))));
            }
        }
        return changes.Count > 0;

        bool HasInternalReference(XElement? source)
        {
            if (source is null)
                return true;
            var references = source.Elements().Where(element => element.Name == C + "numRef" || element.Name == C + "strRef")
                .Take(2).ToArray();
            if (source.Element(C + "multiLvlStrRef") is not null || references.Length > 1 ||
                references is [var reference] && OnlyChild(reference, C + "f") is null)
                return false;
            return ReadReference(source, allowText: true) switch
            {
                null => true,
                { Range: not null } binding => sheets.ContainsKey(binding.Sheet ?? owner.Name),
                _ => false
            };
        }
    }

    private static bool CanRemovePoint(XElement point) =>
        point.Attributes().Count() == 1 && point.Elements().Count() == 1 && !point.Element(C + "v")!.HasAttributes &&
        point.Nodes().All(node => node is XElement || node is XText text && string.IsNullOrWhiteSpace(text.Value));
}
