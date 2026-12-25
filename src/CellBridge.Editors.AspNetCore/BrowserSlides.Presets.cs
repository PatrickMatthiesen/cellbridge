using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private bool TryReadPreset(XElement? preset, bool connector, Bounds bounds,
            out string geometry, out BrowserSlidePath[]? paths, ref bool incomplete)
        {
            geometry = (preset is null ? connector ? "line" : "rect" : (string?)preset.Attribute("prst")) switch
            {
                "straightConnector1" => "line",
                "flowChartProcess" => "rect",
                "flowChartDecision" => "diamond",
                "flowChartConnector" => "ellipse",
                { } name => name,
                null => ""
            };
            paths = null;
            var (curved, segments) = geometry switch
            {
                "bentConnector2" => (false, 2),
                "bentConnector3" => (false, 3),
                "bentConnector4" => (false, 4),
                "bentConnector5" => (false, 5),
                "curvedConnector2" => (true, 2),
                "curvedConnector3" => (true, 3),
                "curvedConnector4" => (true, 4),
                "curvedConnector5" => (true, 5),
                _ => default
            };
            if (segments > 0)
                return TryReadConnector(preset, bounds, curved, segments, out paths, ref incomplete);

            // Visible adjustment handles from ECMA-376 Part 1, presetShapeDefinitions.xml.
            var (primary, secondary) = geometry switch
            {
                "rightArrow" or "leftArrow" or "upArrow" or "downArrow" or "leftRightArrow" or "upDownArrow"
                    => (("adj1", 50_000), ("adj2", 50_000)),
                "roundRect" => ((CornerAdjustmentName, DefaultCornerAdjustment), default),
                "triangle" or "chevron" => (("adj", 50_000), default),
                "parallelogram" or "hexagon" or "plus" => (("adj", 25_000), default),
                "octagon" => (("adj", 29_289), default),
                "star5" => (("adj", 19_098), default),
                _ => default
            };
            Span<int?> adjustments = stackalloc int?[2];
            if (!TryReadPresetAdjustments(preset, [primary.Item1, secondary.Item1], adjustments))
            {
                incomplete = true;
                adjustments.Clear();
            }
            var first = adjustments[0];
            var second = adjustments[1];

            if (geometry is "line" or "rect" or "ellipse" or "rtTriangle" or "diamond" ||
                first is null && geometry is ("roundRect" or "triangle"))
                return true;

            if (_remainingArtwork > 0 && bounds.Width > 0 && bounds.Height > 0)
            {
                var outline = new PresetOutline();
                if (WritePreset(outline, geometry, bounds.Width, bounds.Height,
                        (first ?? primary.Item2) / 100_000d, (second ?? secondary.Item2) / 100_000d) &&
                    outline.Commands <= _remainingArtwork)
                {
                    _remainingArtwork -= outline.Commands;
                    paths = outline.Paths.ToArray();
                    return true;
                }
            }

            incomplete = true;
            // Keep the existing browser outlines when the path budget runs out.
            return geometry is "roundRect" or "triangle" or "chevron" or "parallelogram" or "hexagon";
        }

        private bool TryReadPresetAdjustments(XElement? preset, ReadOnlySpan<string?> names, Span<int?> values)
        {
            values.Clear();
            if (preset?.Elements().FirstOrDefault() is not { } list)
                return true;
            if (list.Name != A + "avLst" || list.ElementsAfterSelf().Any())
                return false;

            foreach (var guide in list.Elements())
            {
                if (guide.Name != A + "gd" || guide.HasElements ||
                    (string?)guide.Attribute("name") is not { } name ||
                    (string?)guide.Attribute("fmla") is not { Length: <= 64 } formula)
                    return false;

                var tokens = formula.AsSpan().Trim();
                if (tokens.Length < 5 || !tokens.StartsWith("val", StringComparison.Ordinal) ||
                    tokens[3] is not (' ' or '\t' or '\n' or '\r') ||
                    !int.TryParse(tokens[4..], NumberStyles.Integer, CultureInfo.InvariantCulture, out var value))
                    return false;
                var index = names.IndexOf(name);
                if (index < 0 || values[index] is not null)
                    return false;
                values[index] = value;
            }
            return true;
        }

        private static bool WritePreset(PresetOutline outline, string name, double w, double h, double a, double b)
        {
            var ss = Math.Min(w, h);
            switch (name)
            {
                case "roundRect":
                    var radius = ss * Math.Clamp(a, 0, MaxCornerPercent / 100);
                    if (radius == 0)
                    {
                        outline.Polygon((0, 0), (w, 0), (w, h), (0, h));
                        break;
                    }
                    outline.Move(radius, 0);
                    outline.Line(w - radius, 0);
                    outline.Arc(radius, radius, w, radius);
                    outline.Line(w, h - radius);
                    outline.Arc(radius, radius, w - radius, h);
                    outline.Line(radius, h);
                    outline.Arc(radius, radius, 0, h - radius);
                    outline.Line(0, radius);
                    outline.Arc(radius, radius, radius, 0);
                    outline.Close();
                    outline.Finish();
                    break;
                case "triangle":
                    outline.Polygon((0, h), (w * Math.Clamp(a, 0, 1), 0), (w, h));
                    break;
                case "chevron":
                    var notch = Math.Clamp(ss * a, 0, w);
                    outline.Polygon((0, 0), (w - notch, 0), (w, h / 2), (w - notch, h), (0, h), (notch, h / 2));
                    break;
                case "parallelogram":
                    var inset = Math.Clamp(ss * a, 0, w);
                    outline.Polygon((0, h), (inset, 0), (w, 0), (w - inset, h));
                    break;
                case "hexagon":
                    var hexCut = Math.Clamp(ss * a, 0, w / 2);
                    outline.Polygon((0, h / 2), (hexCut, 0), (w - hexCut, 0), (w, h / 2), (w - hexCut, h), (hexCut, h));
                    break;
                case "octagon":
                    var corner = ss * Math.Clamp(a, 0, .5);
                    outline.Polygon((0, corner), (corner, 0), (w - corner, 0), (w, corner), (w, h - corner),
                        (w - corner, h), (corner, h), (0, h - corner));
                    break;
                case "plus":
                    var arm = ss * Math.Clamp(a, 0, .5);
                    outline.Polygon((0, arm), (arm, arm), (arm, 0), (w - arm, 0), (w - arm, arm), (w, arm),
                        (w, h - arm), (w - arm, h - arm), (w - arm, h), (arm, h), (arm, h - arm), (0, h - arm));
                    break;
                case "pentagon":
                case "star5":
                    WriteFivePointShape(outline, w, h, name == "star5", Math.Clamp(a, 0, .5) * 2);
                    break;
                case "rightArrow":
                case "leftArrow":
                case "upArrow":
                case "downArrow":
                case "leftRightArrow":
                case "upDownArrow":
                    WriteArrow(outline, name, w, h, a, b);
                    break;
                case "flowChartInputOutput":
                    outline.Polygon((0, h), (w / 5, 0), (w, 0), (w * 4 / 5, h));
                    break;
                case "flowChartTerminator":
                    var end = w * 3475 / 21_600;
                    outline.Move(end, 0);
                    outline.Line(w - end, 0);
                    outline.Arc(end, h / 2, w - end, h);
                    outline.Line(end, h);
                    outline.Arc(end, h / 2, end, 0);
                    outline.Close();
                    outline.Finish();
                    break;
                case "flowChartDocument":
                    outline.Move(0, 0);
                    outline.Line(w, 0);
                    outline.Line(w, h * 17322 / 21_600);
                    outline.Cubic(w / 2, h * 17322 / 21_600, w / 2, h * 23922 / 21_600, 0, h * 20172 / 21_600);
                    outline.Close();
                    outline.Finish();
                    break;
                case "flowChartPredefinedProcess":
                    outline.Polygon((0, 0), (w, 0), (w, h), (0, h));
                    outline.Move(w / 8, 0);
                    outline.Line(w / 8, h);
                    outline.Move(w * 7 / 8, 0);
                    outline.Line(w * 7 / 8, h);
                    outline.Finish(fill: false);
                    break;
                case "flowChartManualInput":
                    outline.Polygon((0, h / 5), (w, 0), (w, h), (0, h));
                    break;
                case "flowChartPreparation":
                    outline.Polygon((0, h / 2), (w / 5, 0), (w * 4 / 5, 0), (w, h / 2), (w * 4 / 5, h), (w / 5, h));
                    break;
                case "flowChartDelay":
                    outline.Move(0, 0);
                    outline.Line(w / 2, 0);
                    outline.Arc(w / 2, h / 2, w / 2, h);
                    outline.Line(0, h);
                    outline.Close();
                    outline.Finish();
                    break;
                case "flowChartOffpageConnector":
                    outline.Polygon((0, 0), (w, 0), (w, h * 4 / 5), (w / 2, h), (0, h * 4 / 5));
                    break;
                default:
                    return false;
            }
            return true;
        }

        private static void WriteArrow(PresetOutline outline, string name, double width, double height,
            double shaftAdjustment, double headAdjustment)
        {
            var vertical = name is "upArrow" or "downArrow" or "upDownArrow";
            var reverse = name is "leftArrow" or "upArrow";
            var both = name is "leftRightArrow" or "upDownArrow";
            var (length, breadth) = vertical ? (height, width) : (width, height);
            var middle = breadth / 2;
            var halfShaft = middle * Math.Clamp(shaftAdjustment, 0, 1);
            var head = Math.Clamp(Math.Min(length, breadth) * headAdjustment, 0, both ? length / 2 : length);
            var (top, bottom, neck) = (middle - halfShaft, middle + halfShaft, length - head);

            if (both)
            {
                Move(0, middle);
                Line(head, 0);
                Line(head, top);
            }
            else
                Move(0, top);
            Line(neck, top);
            Line(neck, 0);
            Line(length, middle);
            Line(neck, breadth);
            Line(neck, bottom);
            if (both)
            {
                Line(head, bottom);
                Line(head, breadth);
            }
            else
                Line(0, bottom);
            outline.Close();
            outline.Finish();

            (double X, double Y) Orient(double u, double v)
            {
                if (reverse)
                    u = length - u;
                return vertical ? (v, u) : (u, v);
            }

            void Move(double u, double v)
            {
                var (x, y) = Orient(u, v);
                outline.Move(x, y);
            }

            void Line(double u, double v)
            {
                var (x, y) = Orient(u, v);
                outline.Line(x, y);
            }
        }

        private static void WriteFivePointShape(PresetOutline outline, double width, double height,
            bool star, double innerScale)
        {
            // The preset coefficients scale the circumscribed ellipse to the shape bounds.
            var centerX = width / 2;
            var radiusX = centerX * 1.05146;
            var centerY = height / 2 * 1.10557;
            var count = star ? 10 : 5;
            outline.Move(centerX, 0);
            for (var point = 1; point < count; point++)
            {
                var (sin, cos) = double.SinCosPi(2d * point / count);
                var scale = star && point % 2 == 1 ? innerScale : 1;
                outline.Line(centerX + radiusX * sin * scale, centerY - centerY * cos * scale);
            }
            outline.Close();
            outline.Finish();
        }

        private sealed class PresetOutline
        {
            private readonly StringBuilder _data = new();
            internal List<BrowserSlidePath> Paths { get; } = [];
            internal int Commands { get; private set; }

            internal void Polygon(params ReadOnlySpan<(double X, double Y)> points)
            {
                Move(points[0].X, points[0].Y);
                foreach (var (x, y) in points[1..])
                    Line(x, y);
                Close();
                Finish();
            }

            internal void Move(double x, double y) => Start('M').Append(CultureInfo.InvariantCulture, $"{x:0.######} {y:0.######} ");
            internal void Line(double x, double y) => Start('L').Append(CultureInfo.InvariantCulture, $"{x:0.######} {y:0.######} ");
            internal void Arc(double rx, double ry, double x, double y) =>
                Start('A').Append(CultureInfo.InvariantCulture, $"{rx:0.######} {ry:0.######} 0 0 1 {x:0.######} {y:0.######} ");
            internal void Cubic(double x1, double y1, double x2, double y2, double x, double y) =>
                Start('C').Append(CultureInfo.InvariantCulture, $"{x1:0.######} {y1:0.######} {x2:0.######} {y2:0.######} {x:0.######} {y:0.######} ");
            internal void Close() => Start('Z');

            internal void Finish(bool fill = true)
            {
                Paths.Add(new(_data.ToString(), fill, true));
                _data.Clear();
            }

            private StringBuilder Start(char command)
            {
                Commands++;
                return _data.Append(command);
            }
        }
    }
}
