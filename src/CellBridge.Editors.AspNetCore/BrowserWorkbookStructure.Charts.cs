using System.Globalization;
using System.Xml.Linq;
using CellBridge.Client;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml.Packaging;
using AxisShift = CellBridge.Editors.AspNetCore.BrowserWorkbookStructure.AxisShift;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookVisuals
{
    internal static IReadOnlyList<ShiftedChart> ShiftCharts(ExcelPackage workbook, WorkbookPart book, WorksheetPart target,
        IReadOnlyDictionary<string, (WorksheetPart Part, bool Visible)> sheets, AxisShift shift)
    {
        if (sheets.Values.Select(sheet => sheet.Part).Distinct().Count() != sheets.Count)
            throw UnsupportedVisual("charts with ambiguous source worksheets");

        var pending = new List<ShiftedChart>();
        var sourceIds = new Lazy<Dictionary<string, uint>>(() =>
            workbook.VisibleWorksheets(BrowserWorkbook.MaxSheets)
                .ToDictionary(sheet => sheet.Name, sheet => sheet.SheetId, StringComparer.OrdinalIgnoreCase));
        var shared = new Lazy<S.SharedStringItem[]>(() =>
            book.SharedStringTablePart?.SharedStringTable?.Elements<S.SharedStringItem>().ToArray() ?? []);
        var remainingCharts = BrowserWorkbookCharts.MaxDistinctChartParts;
        var remainingPoints = BrowserWorkbookCharts.MaxProjectedPoints;
        foreach (var (ownerName, (owner, visible)) in sheets)
        {
            var worksheet = owner.Worksheet!;
            var (drawingPart, drawing) = ReadDrawing(owner, worksheet);
            if (drawingPart is null)
                continue;

            var anchors = drawing.Elements().Take(BrowserWorkbookCharts.MaxCharts + 1).ToArray();
            if (anchors.Length > BrowserWorkbookCharts.MaxCharts || anchors.Length == 0 && owner != target ||
                drawingPart.Parts.Count() != anchors.Length ||
                owner.Parts.Count(pair => pair.OpenXmlPart is DrawingsPart) != 1 || !OnlyInternalParts(drawingPart) ||
                drawing.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
                ChartNodes(drawing).Any(node => node is not XElement))
                throw UnsupportedVisual("complex worksheet drawings");

            var drawingChanged = false;
            foreach (var anchor in anchors)
            {
                if (--remainingCharts < 0)
                    throw UnsupportedVisual("a workbook with too many charts");
                var (part, from, to) = ReadShiftableChart(drawingPart, drawing, anchor);
                var anchorChanged = owner == target && ShiftChartAnchor(anchor, from, to, shift);
                drawingChanged |= anchorChanged;
                var root = ReadPart(part, C + "chartSpace");
                var sources = ReadShiftableSources(root, ownerName, sheets, target, shift, ref remainingPoints);
                if (!anchorChanged && sources.All(source => source.Sheet != target))
                    continue;

                if (!visible || worksheet.ChildElements.Any(child => child is S.SheetProtection or S.ProtectedRanges))
                    throw UnsupportedVisual("chart sources on protected or hidden worksheets");

                var chart = new ShiftedChart(part.Uri, root);
                foreach (var group in sources.GroupBy(source => source.Sheet))
                {
                    if (!sourceIds.Value.TryGetValue(group.First().SheetName, out var sourceId))
                        throw UnsupportedVisual("chart source worksheets");
                    var sourceSheet = workbook.Sheet(sourceId);
                    if (group.Any(source => sourceSheet.IntersectsCalculatedRange(source.OriginalRange)))
                        throw UnsupportedVisual("charts with array or data table sources");
                    var cells = ReadChartCells(group.Key.Worksheet!, new CellRange(
                        new(group.Min(source => source.Range.Start.Row), group.Min(source => source.Range.Start.Column)),
                        new(group.Max(source => source.Range.End.Row), group.Max(source => source.Range.End.Column))));
                    foreach (var source in group)
                        chart.ReadSource(source, cells, shared);
                }

                if (chart.HasPendingFormulas)
                    pending.Add(chart);
                else if (chart.Changed)
                    SavePart(part, root);
            }
            if (drawingChanged)
                SavePart(drawingPart, drawing);
        }
        return pending;
    }

    private static bool OnlyInternalParts(OpenXmlPart part) =>
        !part.ExternalRelationships.Any() && !part.HyperlinkRelationships.Any() && !part.DataPartReferenceRelationships.Any();

    private static (ChartPart Part, DrawingCell From, DrawingCell To) ReadShiftableChart(DrawingsPart part,
        XElement drawing, XElement anchor)
    {
        var frame = anchor.Element(Xdr + "graphicFrame");
        var reference = frame?.Element(A + "graphic")?.Element(A + "graphicData")?.Element(C + "chart");
        if (reference is null || (string?)reference.Attribute(R + "id") is not { } relationship ||
            !part.TryGetPartById(relationship, out var related) || related is not ChartPart chart ||
            chart.Parts.Any() || !OnlyInternalParts(chart) || EditableChartId(part, drawing, anchor, reference, chart) is null ||
            (string?)anchor.Attribute("editAs") is not (null or "twoCell"))
            throw UnsupportedVisual("drawing anchors with shared or unsupported objects");

        var from = anchor.Element(Xdr + "from")!;
        var to = anchor.Element(Xdr + "to")!;
        var start = PositionMarker(from)!.Value;
        var end = PositionMarker(to)!.Value;
        var first = new DrawingCell(start.Row.Cell, start.Column.Cell);
        var last = new DrawingCell(end.Row.Cell, end.Column.Cell);
        var properties = frame!.Element(Xdr + "nvGraphicFramePr")!.Element(Xdr + "cNvPr")!;
        var expected = ChartAnchor(relationship, DrawingObjectId(properties), first, last);
        expected.SetAttributeValue("editAs", (string?)anchor.Attribute("editAs"));
        expected.Element(Xdr + "graphicFrame")!.SetAttributeValue("macro", (string?)frame.Attribute("macro"));
        var expectedProperties = expected.Descendants(Xdr + "cNvPr").Single();
        foreach (var attribute in new[] { "name", "descr", "title", "hidden" })
            expectedProperties.SetAttributeValue(attribute, (string?)properties.Attribute(attribute));
        foreach (var marker in new[] { from, to })
            foreach (var offset in new[] { Xdr + "colOff", Xdr + "rowOff" })
                expected.Element(marker.Name)!.Element(offset)!.Value = marker.Element(offset)!.Value;

        if ((string?)frame.Attribute("macro") is not (null or "") || properties.Attribute("name") is null ||
            new[] { start.Row.Offset, start.Column.Offset, end.Row.Offset, end.Column.Offset }.Any(offset => offset > 4096 * 9525) ||
            !SameChartMarkup(anchor, expected))
            throw UnsupportedVisual("unsupported drawing anchors");

        return (chart, first, last);
    }

    private static bool ShiftChartAnchor(XElement anchor, DrawingCell from, DrawingCell to, AxisShift shift)
    {
        var first = shift.Rows ? from.Row : from.Column;
        var last = shift.Rows ? to.Row : to.Column;
        var start = MoveBoundary(first);
        var end = MoveBoundary(last);
        var grid = BrowserWorkbook.Grid.End;
        var maximum = shift.Rows ? grid.Row : grid.Column;
        var cell = shift.Rows ? Xdr + "row" : Xdr + "col";
        var offset = shift.Rows ? Xdr + "rowOff" : Xdr + "colOff";
        var fromMarker = anchor.Element(Xdr + "from")!;
        var toMarker = anchor.Element(Xdr + "to")!;
        var fromOffset = (int)fromMarker.Element(offset)!;
        var toOffset = (int)toMarker.Element(offset)!;

        if (start > maximum || end > maximum || end == maximum && toOffset != 0)
            throw UnsupportedVisual("an edit that moves a chart outside the browser grid");
        if ((start, fromOffset).CompareTo((end, toOffset)) >= 0)
            throw UnsupportedVisual("an edit that collapses a chart anchor");
        if (start != first)
            fromMarker.Element(cell)!.Value = start.ToString(CultureInfo.InvariantCulture);
        if (end != last)
            toMarker.Element(cell)!.Value = end.ToString(CultureInfo.InvariantCulture);
        return start != first || end != last;

        // A deleted boundary stays at the position now occupied by the following cell.
        int MoveBoundary(int position) => (shift.MapPoint(position + 1) ?? position + 1) - 1;
    }

    internal sealed record ShiftedSource(string SheetName, WorksheetPart Sheet, CellRange OriginalRange, CellRange Range,
        XElement Formula, string MovedFormula, XElement Count, bool Numeric);

    private static List<ShiftedSource> ReadShiftableSources(XElement root, string ownerName,
        IReadOnlyDictionary<string, (WorksheetPart Part, bool Visible)> sheets, WorksheetPart target,
        AxisShift shift, ref int remainingPoints)
    {
        if (BrowserWorkbookCharts.EditableChartBody(root) is not { } body ||
            root.DescendantsAndSelf().Any(node => node.Name.Namespace != C && node.Name.Namespace != A ||
                node.Name.LocalName is "ext" or "extLst" or "externalData" or "pivotSource" or "pivotFmts" or
                    "userShapes" or "multiLvlStrRef" or "dPt" or "dLbl" or "errBars" or "trendline" or "fld" or "blip" ||
                node.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                    attribute.Name.Namespace != XNamespace.None && attribute.Name.Namespace != XNamespace.Xml)))
            throw UnsupportedVisual("charts with unsupported markup");

        var sources = new List<ShiftedSource>();
        var budget = remainingPoints;
        (int Count, int ChangedPoint)? firstSeries = null;
        foreach (var series in body.Elements(C + "ser"))
        {
            if (ReadSource(series, "val") is not { } values)
                throw UnsupportedVisual("charts without basic value sources");
            var categories = ReadSource(series, "cat");
            if ((categories is { } labels && labels != values) || (firstSeries is { } first && first != values))
                throw UnsupportedVisual("charts with mismatched source ranges");
            firstSeries = values;

            if (ReadSource(series, "tx") is { } title && title.Count != 1)
                throw UnsupportedVisual("charts without a single series name");
        }
        remainingPoints = budget;
        if (root.Descendants().Count(node => node.Name == C + "f" || node.Name == C + "strRef" ||
                node.Name == C + "numRef") != sources.Count * 2)
            throw UnsupportedVisual("charts with unrecognized source formulas");
        return sources;

        (int Count, int ChangedPoint)? ReadSource(XElement series, string name)
        {
            var wrappers = series.Elements(C + name).Take(2).ToArray();
            if (wrappers.Length == 0)
                return null;
            if (wrappers is not [var wrapper] || wrapper.Elements().Take(2).ToArray() is not [var reference] ||
                wrapper.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
                ChartNodes(wrapper).Any(node => node != reference))
                throw UnsupportedVisual("charts without basic source references");

            if (name == "tx" && reference.Name == C + "v" &&
                (reference.Value.Length <= BrowserWorkbookCharts.MaxLabel && IsChartText(reference)))
                return (1, -1);

            var numeric = reference.Name == C + "numRef" || reference.Name == C + "numLit";
            var type = numeric ? "num" : "str";
            if ((name == "val" && !numeric) || (name == "tx" && (numeric || reference.Name == C + "strLit")))
                throw UnsupportedVisual("charts without basic source references");

            if (reference.Name == C + (type + "Lit"))
            {
                var literal = ReadChartCache(reference, numeric, null);
                return ((int)literal.Attribute("val")!, -1);
            }

            var cacheName = C + (type + "Cache");
            if (reference.Name != C + (type + "Ref") || !HasChildren(reference, C + "f", cacheName) ||
                reference.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
                ChartNodes(reference).Any(node => node is not XElement) ||
                reference.Element(C + "f") is not { } formula || !IsChartText(formula) ||
                BrowserWorkbookCharts.ReadReference(wrapper, allowText: name != "val") is not { Range: { } original } binding)
                throw UnsupportedVisual("charts without basic source references");

            var sheetName = binding.Sheet ?? ownerName;
            if (!sheets.TryGetValue(sheetName, out var sheet) || !sheet.Visible)
                throw UnsupportedVisual("chart source worksheets");
            var originalCount = BrowserWorkbookCharts.PointCount(original);
            var count = ReadChartCache(reference.Element(cacheName)!, numeric, originalCount);
            var moved = sheet.Part == target ? shift.Map(original) : original;
            if (moved is not { } range || !BrowserWorkbook.Grid.Contains(range.Start) || !BrowserWorkbook.Grid.Contains(range.End) ||
                BrowserWorkbookCharts.PointCount(range) > BrowserWorkbookCharts.MaxPoints)
                throw UnsupportedVisual("an edit that removes a chart source or exceeds the browser chart limits");

            var length = BrowserWorkbookCharts.PointCount(range);
            if ((budget -= length) < 0)
                throw UnsupportedVisual("a workbook with too many chart source points");
            var movedFormula = formula.Value;
            if (range != original)
            {
                var qualifierLength = movedFormula.LastIndexOf('!') + 1;
                var hasEnd = movedFormula.AsSpan(qualifierLength).Contains(':');
                if (!movedFormula.AsSpan(qualifierLength).Equals(AddressText(original, hasEnd), StringComparison.OrdinalIgnoreCase))
                    throw UnsupportedVisual("charts without absolute source references");
                movedFormula = movedFormula[..qualifierLength] + AddressText(range, hasEnd);
            }
            sources.Add(new(sheetName, sheet.Part, original, range, formula, movedFormula, count, numeric));
            var changedPoint = length == originalCount ? -1 : shift.Index - shift.Coordinate(original.Start);
            return (length, changedPoint);
        }

        static string AddressText(CellRange range, bool hasEnd) =>
            Absolute(range.Start) + (hasEnd ? ":" + Absolute(range.End) : "");
    }

    private static bool IsChartText(XElement element) =>
        element.Attributes().All(attribute => attribute.IsNamespaceDeclaration) &&
        element.Nodes().All(node => node is XText and not XCData);

    private static XElement ReadChartCache(XElement cache, bool numeric, int? expectedCount)
    {
        var count = cache.Element(C + "ptCount");
        if (count is null || !int.TryParse((string?)count.Attribute("val"), NumberStyles.None,
                CultureInfo.InvariantCulture, out var length) ||
            length is < 1 or > BrowserWorkbookCharts.MaxPoints || expectedCount is { } required && length != required)
            throw UnsupportedVisual("charts with unsupported caches");

        var points = cache.Elements(C + "pt").Take(length + 1).ToArray();
        var seen = new bool[length];
        foreach (var point in points)
        {
            var value = (string?)point.Element(C + "v");
            if (!int.TryParse((string?)point.Attribute("idx"), NumberStyles.None, CultureInfo.InvariantCulture, out var index) ||
                index < 0 || index >= length || seen[index] ||
                value is not { Length: <= BrowserWorkbookCharts.MaxLabel } ||
                numeric && BrowserWorkbookCharts.Number(value) is null ||
                !SameChartMarkup(point, new XElement(C + "pt", new XAttribute("idx", index), new XElement(C + "v", value))))
                throw UnsupportedVisual("charts with unsupported caches");
            seen[index] = true;
        }

        var format = numeric ? cache.Element(C + "formatCode") : null;
        if (format is not null && (!IsChartText(format) || format.Value.Length > 255) ||
            !SameChartMarkup(cache, new XElement(cache.Name, format, Valued("ptCount", length), points)))
            throw UnsupportedVisual("charts with unsupported caches");
        return count;
    }

    internal sealed class ShiftedChart(Uri uri, XElement root)
    {
        private readonly List<PendingCache> _pending = [];
        internal Uri Uri { get; } = uri;
        internal bool HasPendingFormulas => _pending.Count != 0;
        internal bool Changed { get; private set; }

        private sealed record PendingCache(ShiftedSource Source, string?[] Values,
            List<(int Index, CellAddress Address, string Text)> Formulas);

        internal void ReadSource(ShiftedSource source, Dictionary<CellAddress, S.Cell> cells,
            Lazy<S.SharedStringItem[]> shared)
        {
            var points = new string?[BrowserWorkbookCharts.PointCount(source.Range)];
            var formulas = new List<(int Index, CellAddress Address, string Text)>();
            var index = 0;
            foreach (var address in source.Range.Enumerate(BrowserWorkbookCharts.MaxPoints))
            {
                var cell = cells.GetValueOrDefault(address);
                if (cell?.CellFormula is { } formula)
                    formulas.Add((index, address, formula.Text));
                else
                    points[index] = ChartPoint(source.Numeric, ReadChartCell(cell, shared));
                index++;
            }

            if (formulas.Count > 0)
                _pending.Add(new(source, points, formulas));
            else
                WriteSource(source, points);
        }

        internal void Complete(BrowserFormula.WorkbookCalculator calculator)
        {
            foreach (var (source, values, formulas) in _pending)
            {
                var sheet = calculator.FindSheet(source.SheetName) ??
                    throw UnsupportedVisual("chart source worksheets");
                foreach (var (index, address, formula) in formulas)
                {
                    var (_, value) = calculator.Calculate(sheet, address, formula);
                    values[index] = value switch
                    {
                        { Type: ExcelCellType.Number } => ChartPoint(source.Numeric, (BrowserFormula.Display(value), S.CellValues.Number)),
                        { Type: ExcelCellType.String } => ChartPoint(source.Numeric, (value.RawValue, S.CellValues.String)),
                        { Type: ExcelCellType.Boolean } => ChartPoint(source.Numeric, (value.RawValue, S.CellValues.Boolean)),
                        { Type: ExcelCellType.Blank } => ChartPoint(source.Numeric, (null, null)),
                        { Type: ExcelCellType.Error, RawValue: "#REF!" } => throw BrowserWorkbook.InputError(
                            $"This change would leave chart source {source.SheetName}!{address} with a #REF! error. Check its references or choose a different row or column."),
                        _ => throw BrowserWorkbook.InputError(
                            $"The chart needs a valid result in {source.SheetName}!{address}. Check that formula before changing rows or columns.")
                    };
                }
                WriteSource(source, values);
            }
        }

        internal void Save(ChartPart part) => SavePart(part, root);

        private static string? ChartPoint(bool numeric, (string? Value, S.CellValues? Type) cell) =>
            numeric ? ChartNumber(cell) : ChartLabel(cell);

        private void WriteSource(ShiftedSource source, string?[] values)
        {
            if (source.Formula.Value != source.MovedFormula)
            {
                source.Formula.Value = source.MovedFormula;
                Changed = true;
            }

            var count = source.Count;
            var oldPoints = count.ElementsAfterSelf(C + "pt").ToArray();
            var newPoints = ChartPoints(values).OfType<XElement>().ToArray();
            if ((int)count.Attribute("val")! == values.Length && oldPoints.Length == newPoints.Length &&
                oldPoints.Zip(newPoints).All(pair => SameChartMarkup(pair.First, pair.Second)))
                return;

            count.SetAttributeValue("val", values.Length);
            foreach (var point in oldPoints)
                point.Remove();
            count.AddAfterSelf(newPoints);
            Changed = true;
        }
    }
}

internal static partial class BrowserWorkbook
{
    private static bool CompleteShiftedChartCaches(MemoryStream output,
        IReadOnlyList<BrowserWorkbookVisuals.ShiftedChart> charts, OfficePackageEdit? parts)
    {
        // Evaluate against the finished worksheets, after rebasing cell formulas, names and tables.
        // The source workbook's calculator still sees the pre-edit package.
        output.Position = 0;
        var changed = WithWorkbook(output, workbook =>
        {
            var calculator = new BrowserFormula.WorkbookCalculator(workbook, new());
            foreach (var chart in charts)
                chart.Complete(calculator);
            return charts.Where(chart => chart.Changed).ToDictionary(chart => chart.Uri);
        });
        if (changed.Count == 0)
            return false;

        output.Position = 0;
        var settings = new OpenSettings { AutoSave = false, MaxCharactersInPart = Limits.MaxPartBytes };
        using (var package = parts?.Open())
        using (var document = package is null ? SpreadsheetDocument.Open(output, isEditable: true, settings)
            : SpreadsheetDocument.Open(package, settings))
        {
            foreach (var part in document.WorkbookPart!.WorksheetParts.SelectMany(sheet => sheet.DrawingsPart?.ChartParts ?? []))
                if (changed.Remove(part.Uri, out var chart))
                    chart.Save(part);
            if (changed.Count != 0)
                throw new InvalidDataException("A chart part is missing from the edited workbook.");
        }
        if (output.Length > Limits.MaxPackageBytes)
            throw InputError("The edited workbook exceeds the browser's file size limit.");
        return true;
    }
}
