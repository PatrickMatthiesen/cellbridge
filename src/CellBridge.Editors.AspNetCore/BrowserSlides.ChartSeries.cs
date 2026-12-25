using System.Text.Json.Serialization;
using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
[JsonNumberHandling(JsonNumberHandling.Strict)]
internal sealed record BrowserSlideChartSeriesEdit([property: JsonRequired] uint SlideId,
    [property: JsonRequired] int Series, string? Color = null, bool? Dashed = null, bool? Markers = null);

internal sealed record BrowserSlideChartSeriesEdits(int[] Colors, int[] Lines);

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private static readonly string[] ColumnSeriesOrder =
            ["idx", "order", "tx", "spPr", "invertIfNegative", "dLbls", "cat", "val"];
        private static readonly string[] LineSeriesOrder =
            ["idx", "order", "tx", "spPr", "marker", "dLbls", "cat", "val", "smooth"];
        private static readonly string[] ImportedLineSeriesOrder =
            ["idx", "order", "tx", "spPr", "invertIfNegative", "dLbls", "marker", "cat", "val", "smooth"];
        private static readonly string[] ChartShapeOrder =
            ["xfrm", "prstGeom", "solidFill", "ln", "effectLst", "scene3d", "sp3d", "extLst"];
        private static readonly string[] ChartLineOrder =
            ["solidFill", "prstDash", "round", "headEnd", "tailEnd", "extLst"];
        private static readonly string[] ChartMarkerOrder = ["symbol", "size", "spPr"];

        private sealed record ChartSeriesStyle(XElement Series, bool Line, bool CanColor, bool CanEditLine);

        private MemoryStream EditChartSeries(BrowserSlideEdit edit)
        {
            var slide = _slides[edit.Slide];
            if (edit is not { Shape: > 0 and { } shape, ChartSeries: { } command, X: null, Y: null,
                    Width: null, Height: null, Type: null, Text: null, Data: null, Color: null, Row: 0, Column: 0,
                    Rows: 1, Columns: 1, Target: null, Positions: null, ExtraProperties: null or { Count: 0 } } ||
                command.SlideId != slide.Id || command.Series < 0 ||
                command is { Color: null, Dashed: null, Markers: null })
                throw new InvalidDataException("Choose a chart series on the current slide and send its color, dash or markers.");

            var color = command.Color;
            if (color is not null && (color.Length != 7 || color[0] != '#' || !color[1..].All(Uri.IsHexDigit)))
                throw new InvalidDataException("Enter a chart series color in #RRGGBB form.");

            var frame = slide.Tree.Elements(P + "graphicFrame").FirstOrDefault(element => Id(ShapeProperties(element)) == shape);
            if (frame is null || FindProjectedChart(frame) is not { } native || command.Series >= native.Chart.Series.Length)
                throw InvalidChartSeriesStyle();

            using var editable = ReadEditableChart(slide, frame, native);
            if (editable is null || ReadChartSeriesStyles(frame, native, editable) is not { } styles ||
                styles[command.Series] is not { } style ||
                color is not null && !style.CanColor ||
                (command.Dashed.HasValue || command.Markers.HasValue) && !style.CanEditLine)
                throw InvalidChartSeriesStyle();

            var saved = native.Chart.Series[command.Series];
            var changeColor = color is not null && !string.Equals(color, saved.Color, StringComparison.OrdinalIgnoreCase);
            var changeDash = command.Dashed is { } dashed && dashed != saved.Dashed;
            var changeMarkers = command.Markers is { } markers && markers != saved.Markers;
            if (!changeColor && !changeDash && !changeMarkers)
                return _zip.UnchangedForEditor();

            var c = SlideChartNamespace;
            if (changeColor || changeDash)
            {
                var properties = style.Series.Element(c + "spPr");
                if (properties is null)
                {
                    properties = new XElement(c + "spPr");
                    (style.Series.Element(c + "tx") ?? style.Series.Element(c + "order")!).AddAfterSelf(properties);
                }

                var owner = style.Line ? GetOrInsertDrawingChild(properties, "ln", ChartShapeOrder) : properties;
                if (changeColor)
                {
                    var fill = GetOrInsertDrawingChild(owner, "solidFill", style.Line ? ChartLineOrder : ChartShapeOrder);
                    var rgb = color![1..].ToUpperInvariant();
                    var current = fill.Elements().SingleOrDefault();
                    if (current?.Name == A + "srgbClr")
                        current.SetAttributeValue("val", rgb);
                    else
                    {
                        var replacement = new XElement(A + "srgbClr", new XAttribute("val", rgb));
                        if (current is null)
                            fill.Add(replacement);
                        else
                            current.ReplaceWith(replacement);
                    }
                }
                if (changeDash)
                    GetOrInsertDrawingChild(owner, "prstDash", ChartLineOrder)
                        .SetAttributeValue("val", command.Dashed == true ? "dash" : "solid");
            }

            if (changeMarkers)
            {
                var marker = style.Series.Element(c + "marker") ??
                    InsertChartStyleChild(style.Series, c + "marker", LineSeriesOrder, name => name);
                var symbol = marker.Element(c + "symbol") ??
                    InsertChartStyleChild(marker, c + "symbol", ChartMarkerOrder, name => name);
                symbol.SetAttributeValue("val", command.Markers == true ? "circle" : "none");
            }

            if (BrowserWorkbookCharts.ReadSlideCache(editable.Chart.Root!) is not { } projected ||
                projected.Series.Length != native.Chart.Series.Length)
                throw InvalidChartSeriesStyle();
            var updated = ResolveChartAccents(slide, projected).Series[command.Series];
            if (!string.Equals(updated.Color, changeColor ? color : saved.Color, StringComparison.OrdinalIgnoreCase) ||
                updated.Dashed != (command.Dashed ?? saved.Dashed) || updated.Markers != (command.Markers ?? saved.Markers))
                throw InvalidChartSeriesStyle();

            return _zip.RewriteForEditor(new Dictionary<string, XDocument> { [editable.Path] = editable.Chart },
                new HashSet<string>(), Limits, _budget);
        }

        private static InvalidDataException InvalidChartSeriesStyle() =>
            new("This chart series is read-only or its saved series are unavailable.");

        private BrowserSlideChartSeriesEdits? ReadChartSeriesEdits(XElement frame, SlideChartFrame native, EditableChart? editable)
        {
            if (editable is null || ReadChartSeriesStyles(frame, native, editable) is not { } styles)
                return null;

            var colors = Enumerable.Range(0, styles.Length).Where(index => styles[index]?.CanColor == true).ToArray();
            var lines = Enumerable.Range(0, styles.Length).Where(index => styles[index]?.CanEditLine == true).ToArray();
            return colors.Length > 0 || lines.Length > 0 ? new(colors, lines) : null;
        }

        private ChartSeriesStyle?[]? ReadChartSeriesStyles(XElement frame, SlideChartFrame native, EditableChart editable)
        {
            if (native.Protected || native.Chart.Kind is not ("column" or "bar" or "line") ||
                !TryReadObjectLocks(frame, out var locks) || !HasValidChartTransformMarkup(frame, native, locks))
                return null;

            var c = SlideChartNamespace;
            var plot = editable.Chart.Root!.Element(c + "chart")!.Element(c + "plotArea")!;
            var line = native.Chart.Kind == "line";
            var bodies = plot.Elements(c + (line ? "lineChart" : "barChart"));
            // ReadEditableChart verifies unique native IDs and matches each c:order to the projection index.
            return bodies.SelectMany(body => body.Elements(c + "ser")).Select(ReadStyle).ToArray();

            ChartSeriesStyle? ReadStyle(XElement series)
            {
                var order = line ? LineSeriesOrder : ColumnSeriesOrder;
                if (!OnlyAttributes(series) ||
                    !HasChartStyleOrder(series, c, order, name => name) && !HasImportedLineOrder(series))
                    return null;

                var properties = series.Element(c + "spPr");
                var stroke = properties?.Element(A + "ln");
                if (properties is not null && (!OnlyAttributes(properties, "bwMode") ||
                        !HasChartStyleOrder(properties, A, ChartShapeOrder, DrawingStyleSlot)) ||
                    line && stroke is not null && (!OnlyAttributes(stroke, "w", "cap", "cmpd", "algn") ||
                        !HasChartStyleOrder(stroke, A, ChartLineOrder, DrawingStyleSlot)))
                    return null;

                var fill = (line ? stroke : properties)?.Elements()
                    .FirstOrDefault(element => DrawingStyleSlot(element.Name.LocalName) == "solidFill");
                var canColor = IsSimpleChartSeriesFill(fill) &&
                    (line || IsFalseSeriesSetting(series, "invertIfNegative") && IsFalseSeriesSetting(series.Parent!, "varyColors"));
                return new(series, line, canColor, line && CanEditLineStyle(series, stroke, fill));
            }

            // Some imported lines carry the bar-only invertIfNegative flag and put labels before an existing marker.
            // In-place edits leave that markup alone. Marker insertion is limited to the standard sequence.
            bool HasImportedLineOrder(XElement series) =>
                line && series.Element(c + "invertIfNegative") is not null && IsFalseSeriesSetting(series, "invertIfNegative") &&
                series.Element(c + "marker") is not null &&
                HasChartStyleOrder(series, c, ImportedLineSeriesOrder, name => name);
        }

        private bool CanEditLineStyle(XElement series, XElement? stroke, XElement? fill)
        {
            var c = SlideChartNamespace;
            var preset = stroke?.Element(A + "prstDash");
            var marker = series.Element(c + "marker");
            var symbol = marker?.Element(c + "symbol");
            var bodyMarkers = series.Parent!.Elements(c + "marker").Take(2).ToArray();
            return fill?.Name != A + "noFill" && stroke?.Element(A + "custDash") is null &&
                (preset is null || ChartStyleScalar(preset) is "solid" or "dot" or "dash" or "lgDash" or "dashDot" or
                    "lgDashDot" or "lgDashDotDot" or "sysDash" or "sysDot" or "sysDashDot" or "sysDashDotDot") &&
                (bodyMarkers is [] || bodyMarkers is [var setting] && IsValidChartSeriesBoolean(ChartStyleScalar(setting))) &&
                (marker is null || OnlyAttributes(marker) && HasChartStyleOrder(marker, c, ChartMarkerOrder, name => name) &&
                    (symbol is null || ChartStyleScalar(symbol) is "none" or "auto" or "circle" or "dash" or "diamond" or
                        "dot" or "picture" or "plus" or "square" or "star" or "triangle" or "x") &&
                    (marker.Element(c + "size") is not { } size ||
                        TryChartIndex(ChartStyleScalar(size), out var markerSize) && markerSize is >= 2 and <= 72));
        }

        private static string? ChartStyleScalar(XElement element) =>
            string.IsNullOrWhiteSpace(element.Value) ? ChartScalar(element) : null;

        private static bool IsValidChartSeriesBoolean(string? value) => value is "0" or "1" or "false" or "true";

        private static bool IsFalseSeriesSetting(XElement parent, string name)
        {
            var settings = parent.Elements(SlideChartNamespace + name).Take(2).ToArray();
            return settings is [] || settings is [var setting] && IsOff(ChartStyleScalar(setting));
        }

        private bool IsSimpleChartSeriesFill(XElement? fill) =>
            fill is null || fill.Name == A + "solidFill" && OnlyAttributes(fill) &&
            HasOnlyChartStyleContent(fill) && fill.Elements().Take(2).ToArray() is [var color] &&
            ChartStyleScalar(color) is { } value &&
            (color.Name == A + "srgbClr" && value.Length == 6 && value.All(Uri.IsHexDigit) ||
                color.Name == A + "schemeClr" && value is "bg1" or "tx1" or "bg2" or "tx2" or "accent1" or "accent2" or
                    "accent3" or "accent4" or "accent5" or "accent6" or "hlink" or "folHlink" or "phClr" or "dk1" or "lt1" or "dk2" or "lt2");

        private static string DrawingStyleSlot(string name) => name switch
        {
            "custGeom" => "prstGeom",
            "noFill" or "gradFill" or "blipFill" or "pattFill" or "grpFill" => "solidFill",
            "effectDag" => "effectLst",
            "custDash" => "prstDash",
            "bevel" or "miter" => "round",
            _ => name
        };

        private static bool HasChartStyleOrder(XElement parent, XNamespace ns, string[] order, Func<string, string> slot)
        {
            if (!HasOnlyChartStyleContent(parent))
                return false;
            var previous = -1;
            foreach (var child in parent.Elements())
            {
                var index = Array.IndexOf(order, slot(child.Name.LocalName));
                if (child.Name.Namespace != ns || index <= previous)
                    return false;
                previous = index;
            }
            return true;
        }

        private static bool HasOnlyChartStyleContent(XElement parent) =>
            parent.Nodes().OfType<XText>().All(text => string.IsNullOrWhiteSpace(text.Value));

        private XElement GetOrInsertDrawingChild(XElement parent, string child, string[] order) =>
            parent.Element(A + child) ?? InsertChartStyleChild(parent, A + child, order, DrawingStyleSlot);

        private static XElement InsertChartStyleChild(XElement parent, XName name, string[] order, Func<string, string> slot)
        {
            var child = new XElement(name);
            var index = Array.IndexOf(order, slot(name.LocalName));
            var next = parent.Elements().FirstOrDefault(element => Array.IndexOf(order, slot(element.Name.LocalName)) > index);
            if (next is null)
                parent.Add(child);
            else
                next.AddBeforeSelf(child);
            return child;
        }
    }
}
