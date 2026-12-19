using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Client.Word;

internal sealed record WordChartLayout(string Direction, string[] Categories, WordChartSeries[] Series,
    double? Min, double? Max, double? MajorUnit, double Width, double Height, string Align, string? Title,
    string? Description, bool ShowLegend);

internal sealed record WordChartSeries(string Name, string? Color, double?[] Values);

internal static partial class WordEditingPackage
{
    private sealed partial class Document
    {
        private const int MaxChartOccurrences = 24;
        private const int MaxChartParts = 16;
        private const int MaxChartPartBytes = 128 * 1024;
        private const int MaxChartCategories = 24;
        private const int MaxChartSeries = 6;
        private const int MaxChartLabel = 120;
        private const double MaxChartValue = 1e12;
        private const int EmusPerCssPixel = 9525;
        private const string ChartContentType = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

        private Dictionary<string, string>? _chartPaths;
        private Dictionary<XElement, WordChartLayout>? _chartLayouts;

        private sealed record ChartReference(string Id, double Width, double Height, string Align, string? Description);
        private sealed record ChartData(string Direction, string[] Categories, WordChartSeries[] Series,
            double? Min, double? Max, double? MajorUnit, string? Title, bool ShowLegend);

        private XNamespace ChartNamespace => _word.NamespaceName == Strict
            ? "http://purl.oclc.org/ooxml/drawingml/chart"
            : "http://schemas.openxmlformats.org/drawingml/2006/chart";
        private XNamespace ChartDrawingNamespace => _word.NamespaceName == Strict
            ? "http://purl.oclc.org/ooxml/drawingml/main"
            : "http://schemas.openxmlformats.org/drawingml/2006/main";

        private void IndexCharts(MainDocumentPart main)
        {
            if (_limits != ProjectionLimits)
                return;

            // Take only direct internal relationships. The package can close before the view is built.
            _chartPaths = main.Parts.Where(pair => pair.OpenXmlPart is ChartPart { ContentType: ChartContentType })
                .ToDictionary(pair => pair.RelationshipId, pair => PartPath(pair.OpenXmlPart), StringComparer.Ordinal);
        }

        private WordChartLayout? ReadChartLayout(XElement block)
        {
            if (_chartPaths is not { Count: > 0 } paths)
                return null;

            _chartLayouts ??= ReadChartLayouts(paths);
            return _chartLayouts.GetValueOrDefault(block);
        }

        private Dictionary<XElement, WordChartLayout> ReadChartLayouts(Dictionary<string, string> paths)
        {
            var layouts = new Dictionary<XElement, WordChartLayout>();
            var loaded = new Dictionary<string, ChartData?>(StringComparer.Ordinal);
            var ranges = BlockRanges;
            var chartBudget = new PackageMemoryBudget(16 * 1024 * 1024);
            for (var index = 0; index < _blocks.Length; index++)
            {
                var block = _blocks[index];
                if (!ranges[index].Isolated ||
                    ReadChartReference(block) is not { } reference || !paths.TryGetValue(reference.Id, out var path))
                    continue;

                if (!loaded.TryGetValue(path, out var chart))
                {
                    if (loaded.Count == MaxChartParts)
                        continue;
                    chart = ReadChartPart(path, chartBudget);
                    loaded.Add(path, chart);
                }
                if (chart is null)
                    continue;

                layouts.Add(block, new WordChartLayout(chart.Direction, chart.Categories, chart.Series,
                    chart.Min, chart.Max, chart.MajorUnit, reference.Width, reference.Height, reference.Align,
                    chart.Title, reference.Description, chart.ShowLegend));
                if (layouts.Count == MaxChartOccurrences)
                    break;
            }
            return layouts;
        }

        private ChartReference? ReadChartReference(XElement block)
        {
            if (block.Name != W("p") || !_displayableDefaults ||
                !StyleAllowsDisplay(_defaultCharacterStyleId, "character") || !ParagraphAllowsDisplay(block) ||
                block.Descendants().Any(IsDeletionRangeStart) ||
                !HasChartChildren(block, W("pPr"), W("r")) || block.Element(W("r")) is not { } run ||
                !PropertiesAllowDisplay(run, "rPr", "rStyle", null, "character") ||
                !HasChartChildren(run, W("rPr"), W("drawing"), W("lastRenderedPageBreak")) ||
                run.Element(W("lastRenderedPageBreak")) is { } pageBreak && !IsRenderedPageBreak(pageBreak) ||
                run.Element(W("drawing")) is not { } drawing)
                return null;

            var properties = block.Element(W("pPr"));
            if (properties?.Elements().Any(property => property.Name.Namespace != _word ||
                    !ParagraphProperties.Contains(property.Name.LocalName)) == true ||
                properties?.Descendants().Any(node => node.Name.Namespace == _word &&
                    node.Name.LocalName is "pPrChange" or "rPrChange" or "ins" or "del" or "moveFrom" or "moveTo") == true ||
                run.Element(W("rPr"))?.Elements().Any(property => !IsSupportedRunProperty(property)) == true ||
                !IsNumberingDisabled(properties) && (properties?.Element(W("numPr")) is not null || HasInheritedNumbering(properties)))
                return null;

            var align = ReadAlignment(properties, AttributeValue(properties?.Element(W("pStyle"))) ?? _defaultStyleId);
            XNamespace wp = _word.NamespaceName == Strict
                ? "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing"
                : "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
            XNamespace r = _word.NamespaceName == Strict
                ? "http://purl.oclc.org/ooxml/officeDocument/relationships"
                : "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            var a = ChartDrawingNamespace;
            var c = ChartNamespace;
            if (align is null || !HasChartChildren(drawing, wp + "inline") ||
                drawing.Element(wp + "inline") is not { } inline ||
                !HasChartChildren(inline, wp + "extent", wp + "effectExtent", wp + "docPr", wp + "cNvGraphicFramePr", a + "graphic") ||
                inline.Element(wp + "docPr") is not { } doc || doc.Attribute("hidden") is { } hidden && !IsOff(hidden.Value) ||
                inline.Element(wp + "extent") is not { } extent ||
                !TryReadChartPixels(extent, "cx", out var width) || !TryReadChartPixels(extent, "cy", out var height) ||
                inline.Element(a + "graphic") is not { } graphic || !HasChartChildren(graphic, a + "graphicData") ||
                graphic.Element(a + "graphicData") is not { } data || (string?)data.Attribute("uri") != c.NamespaceName ||
                !HasChartChildren(data, c + "chart") || data.Element(c + "chart") is not { } chart ||
                chart.HasElements || HasOtherNodes(chart) ||
                (string?)chart.Attribute(r + "id") is not { Length: > 0 } id)
                return null;

            var description = (string?)doc.Attribute("descr") ?? (string?)doc.Attribute("title");
            return new ChartReference(id, width, height, align, ChartLabel(description));
        }

        private ChartData? ReadChartPart(string path, PackageMemoryBudget budget)
        {
            if (!_zip.Contains(path) || _zip.PartLength(path) is <= 0 or > MaxChartPartBytes)
                return null;

            try
            {
                return ReadChartData(_zip.ReadXml(path, budget, 32).Root);
            }
            catch (Exception error) when (error is InvalidDataException or IOException or XmlException or InvalidOperationException)
            {
                // Invalid optional drawing data must not prevent the editable document from opening.
                return null;
            }
        }

        private ChartData? ReadChartData(XElement? root)
        {
            var c = ChartNamespace;
            if (root?.Name != c + "chartSpace" || root.Elements(c + "chart").SingleOrDefault() is not { } chart ||
                chart.Elements(c + "plotArea").SingleOrDefault() is not { } plot ||
                !HasChartChildren(plot, c + "layout", c + "barChart", c + "catAx", c + "valAx", c + "spPr") ||
                plot.Element(c + "barChart") is not { } bars || bars.Element(c + "extLst") is not null)
                return null;

            var direction = ChartVal(bars, c + "barDir");
            var blankDisplay = ChartVal(chart, c + "dispBlanksAs");
            if (direction is not ("bar" or "col") || ChartVal(bars, c + "grouping") is not (null or "clustered") ||
                blankDisplay is not (null or "gap" or "zero"))
                return null;

            var categoryScale = plot.Element(c + "catAx")?.Elements(c + "scaling").SingleOrDefault();
            var valueScale = plot.Element(c + "valAx")?.Elements(c + "scaling").SingleOrDefault();
            var orientation = ChartVal(categoryScale, c + "orientation");
            if (orientation is not (null or "minMax" or "maxMin") ||
                ChartVal(valueScale, c + "orientation") is not (null or "minMax") ||
                categoryScale?.Elements().Any(element => element.Name != c + "orientation") == true ||
                valueScale?.Element(c + "logBase") is not null ||
                !TryReadAxisNumber(valueScale, c + "min", out var min) ||
                !TryReadAxisNumber(valueScale, c + "max", out var max) ||
                !TryReadAxisNumber(plot.Element(c + "valAx"), c + "majorUnit", out var majorUnit) ||
                min >= max || majorUnit <= 0)
                return null;

            var entries = bars.Elements(c + "ser").Take(MaxChartSeries + 1).ToArray();
            if (entries.Length is 0 or > MaxChartSeries)
                return null;

            var series = new SortedDictionary<int, WordChartSeries>();
            string?[]? categoryPoints = null;
            for (var index = 0; index < entries.Length; index++)
            {
                var entry = entries[index];
                var order = index;
                var orderValue = ChartVal(entry, c + "order");
                if (orderValue is not null && !TryReadChartIndex(orderValue, out order) ||
                    entry.Element(c + "extLst") is not null ||
                    ReadChartPoints(entry.Elements(c + "cat").SingleOrDefault(), allowText: true) is not { } labels ||
                    ReadChartPoints(entry.Elements(c + "val").SingleOrDefault(), allowText: false) is not { } data ||
                    labels.Length != data.Length ||
                    !TryReadChartValues(data, blankDisplay == "zero", out var values))
                    return null;

                if (categoryPoints is not null && !categoryPoints.SequenceEqual(labels, StringComparer.Ordinal))
                    return null;
                categoryPoints ??= labels;
                var tx = entry.Elements(c + "tx").SingleOrDefault();
                var name = ChartLabel(ReadChartText(tx)) ?? $"Series {order + 1L}";
                var a = ChartDrawingNamespace;
                var rgb = (string?)entry.Element(c + "spPr")?.Element(a + "solidFill")?.Element(a + "srgbClr")?.Attribute("val");
                if (!series.TryAdd(order, new WordChartSeries(name, rgb is not null && IsRgb(rgb) ? "#" + rgb : null, values)))
                    return null;
            }

            var ordered = series.Values.ToArray();
            if (categoryPoints is null || !ordered.Any(item => item.Values.Any(value => value.HasValue)))
                return null;
            var categories = categoryPoints.Select(label => ChartLabel(label) ?? "").ToArray();
            if (direction == "bar" ? orientation != "maxMin" : orientation == "maxMin")
            {
                Array.Reverse(categories);
                foreach (var item in ordered)
                    Array.Reverse(item.Values);
            }

            var title = ReadChartText(chart.Element(c + "title")?.Element(c + "tx"));
            return new ChartData(direction, categories, ordered, min, max, majorUnit, ChartLabel(title),
                chart.Element(c + "legend") is not null);
        }

        private string? ReadChartText(XElement? text)
        {
            var c = ChartNamespace;
            if (text?.Element(c + "rich") is { } rich)
                return string.Concat(rich.Descendants(ChartDrawingNamespace + "t").Take(MaxChartLabel).Select(node => node.Value));
            return text?.Element(c + "v")?.Value ??
                (ReadChartPoints(text, allowText: true) is { Length: 1 } cached ? cached[0] : null);
        }

        private string?[]? ReadChartPoints(XElement? source, bool allowText)
        {
            var c = ChartNamespace;
            if (source?.Elements().SingleOrDefault() is not { } data || data.Name.Namespace != c)
                return null;

            var cache = data.Name.LocalName switch
            {
                "strRef" when allowText => data.Elements(c + "strCache").SingleOrDefault(),
                "numRef" => data.Elements(c + "numCache").SingleOrDefault(),
                "strLit" when allowText => data,
                "numLit" => data,
                _ => null
            };
            if (cache is null || !TryReadChartIndex(ChartVal(cache, c + "ptCount"), out var count) ||
                count is 0 or > MaxChartCategories)
                return null;

            var points = new string?[count];
            foreach (var point in cache.Elements(c + "pt"))
            {
                if (!TryReadChartIndex((string?)point.Attribute("idx"), out var index) || index >= points.Length ||
                    points[index] is not null || point.Elements(c + "v").SingleOrDefault() is not { HasElements: false } value)
                    return null;
                points[index] = value.Value;
            }
            return points;
        }

        private static bool TryReadChartValues(string?[] data, bool zeroForBlank, out double?[] values)
        {
            values = new double?[data.Length];
            for (var index = 0; index < data.Length; index++)
            {
                if (string.IsNullOrWhiteSpace(data[index]))
                    values[index] = zeroForBlank ? 0 : null;
                else if (TryReadChartNumber(data[index], out var value))
                    values[index] = value;
                else
                    return false;
            }
            return true;
        }

        private static string? ChartVal(XElement? element, XName name) =>
            (string?)element?.Elements(name).SingleOrDefault()?.Attribute("val");

        private static bool TryReadAxisNumber(XElement? axis, XName name, out double? value)
        {
            value = null;
            if (axis?.Elements(name).SingleOrDefault() is not { } element)
                return true;
            if (!TryReadChartNumber((string?)element.Attribute("val"), out var parsed))
                return false;
            value = parsed;
            return true;
        }

        private static bool TryReadChartNumber(string? text, out double value) =>
            double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out value) &&
            double.IsFinite(value) && Math.Abs(value) <= MaxChartValue;

        private static bool TryReadChartIndex(string? text, out int index) =>
            int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out index);

        private static bool TryReadChartPixels(XElement extent, string attribute, out double pixels)
        {
            pixels = 0;
            if (!TryReadChartIndex((string?)extent.Attribute(attribute), out var emus) ||
                emus <= 0 || emus > 1920 * EmusPerCssPixel)
                return false;
            pixels = (double)emus / EmusPerCssPixel;
            return true;
        }

        private static string? ChartLabel(string? text)
        {
            var label = text?.Trim();
            if (string.IsNullOrEmpty(label))
                return null;
            return label.Length <= MaxChartLabel ? label :
                label[..(char.IsHighSurrogate(label[MaxChartLabel - 1]) ? MaxChartLabel - 1 : MaxChartLabel)];
        }

        private static bool HasChartChildren(XElement element, params XName[] names) =>
            !HasOtherNodes(element) && element.Elements().All(child => names.Contains(child.Name)) &&
            element.Elements().GroupBy(child => child.Name).All(group => group.Count() == 1);
    }
}
