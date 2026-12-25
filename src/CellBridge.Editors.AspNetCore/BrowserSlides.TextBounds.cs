using System.Globalization;
using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private readonly record struct TextInsets(double Left, double Top, double Right, double Bottom);

        private BrowserSlideTextBox ReadTextBox(XElement body, ShapeFormatting shape, TextInsets geometry, bool editable)
        {
            XElement?[] properties = [body.Element(A + "bodyPr"),
                shape.Layout?.Element(P + "txBody")?.Element(A + "bodyPr"),
                shape.Master?.Element(P + "txBody")?.Element(A + "bodyPr")];
            double Inset(string name, double fallback) => int.TryParse(FirstAttribute(properties, name),
                NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value / EmuPerPoint : fallback;

            var (left, top, right, bottom) = (Inset("lIns", 7.2), Inset("tIns", 3.6), Inset("rIns", 7.2), Inset("bIns", 3.6));
            var bodyInsets = new TextInsets(left, top, right, bottom);
            var wrap = FirstAttribute(properties, "wrap") switch { "square" => true, "none" => false, _ => (bool?)null };
            var bounds = shape.Bounds!;
            // Keep the text editable on an axis where the shape and body insets leave no room.
            if (left + right + geometry.Left + geometry.Right < bounds.Width)
            {
                left += geometry.Left;
                right += geometry.Right;
            }
            if (top + bottom + geometry.Top + geometry.Bottom < bounds.Height)
            {
                top += geometry.Top;
                bottom += geometry.Bottom;
            }
            var anchor = FirstAttribute(properties, "anchor");
            return editable ? new(left, top, right, bottom, anchor, wrap, bodyInsets.Left, bodyInsets.Top,
                bodyInsets.Right, bodyInsets.Bottom) : new(left, top, right, bottom, anchor, wrap);
        }

        private TextInsets ReadCustomTextInsets(XElement geometry, Bounds bounds, Dictionary<string, string?>? guides,
            ref bool incomplete)
        {
            var rectangle = geometry.Element(A + "rect");
            if (rectangle is null)
                return default;
            if (_remainingArtwork <= 0 || rectangle.HasElements || rectangle.ElementsAfterSelf(rectangle.Name).Any())
            {
                incomplete = true;
                return default;
            }

            _remainingArtwork--;
            // Text rectangles use the shape extents in EMUs, independent of path dimensions.
            var width = bounds.Width * EmuPerPoint;
            var height = bounds.Height * EmuPerPoint;
            var resolver = new GeometryGuideResolver(this, guides, width, height);
            if (Edge("l", width) is { } left && Edge("t", height) is { } top &&
                Edge("r", width) is { } right && Edge("b", height) is { } bottom && right > left && bottom > top)
                return new(left / EmuPerPoint, top / EmuPerPoint, (width - right) / EmuPerPoint,
                    (height - bottom) / EmuPerPoint);

            incomplete = true;
            return default;

            double? Edge(string name, double extent)
            {
                var token = (string?)rectangle.Attribute(name);
                var value = GuideInteger(token) ?? resolver.Resolve(token);
                return value is { } edge && Math.Abs(edge / extent) <= MaxGeometryExtentRatio ? edge : null;
            }
        }

        private TextInsets ReadPresetTextInsets(XElement? preset, string geometry, Bounds bounds)
        {
            // Text rectangles from ECMA-376 Part 1, presetShapeDefinitions.xml.
            var (width, height) = (bounds.Width, bounds.Height);
            switch (geometry)
            {
                case "ellipse":
                    var fraction = (1 - double.CosPi(.25)) / 2;
                    return new(width * fraction, height * fraction, width * fraction, height * fraction);
                case "diamond":
                    return new(width / 4, height / 4, width / 4, height / 4);
                case "roundRect":
                    var radius = Math.Min(width, height) * PresetAdjustment(preset, "adj", 16_667, 50_000);
                    var corner = radius * .29289;
                    return new(corner, corner, corner, corner);
                case "triangle":
                    var left = width * PresetAdjustment(preset, "adj", 50_000, 100_000) / 2;
                    return new(left, height / 2, width / 2 - left, 0);
                case "rtTriangle":
                    return new(width / 12, height * 7 / 12, width * 5 / 12, height / 12);
                case "rightArrow" or "leftArrow" or "upArrow" or "downArrow" or "leftRightArrow" or "upDownArrow":
                    return ReadArrowTextInsets(preset, geometry, width, height);
                default:
                    return default;
            }
        }

        private double PresetAdjustment(XElement? preset, string name, int fallback, int maximum)
        {
            Span<int?> adjustments = stackalloc int?[2];
            var value = TryReadPresetAdjustments(preset, [name], adjustments) ? adjustments[0] ?? fallback : fallback;
            return Math.Clamp(value, 0, maximum) / 100_000d;
        }

        private TextInsets ReadArrowTextInsets(XElement? preset, string geometry, double width, double height)
        {
            var vertical = geometry is "upArrow" or "downArrow" or "upDownArrow";
            var both = geometry is "leftRightArrow" or "upDownArrow";
            var (length, breadth) = vertical ? (height, width) : (width, height);
            Span<int?> adjustments = stackalloc int?[2];
            if (!TryReadPresetAdjustments(preset, ["adj1", "adj2"], adjustments))
                adjustments.Clear();
            var shaftRatio = Math.Clamp((adjustments[0] ?? 50_000) / 100_000d, 0, 1);
            var headLength = Math.Clamp(Math.Min(length, breadth) * (adjustments[1] ?? 50_000) / 100_000d,
                0, both ? length / 2 : length);
            var side = breadth * (1 - shaftRatio) / 2;
            var tip = headLength * shaftRatio;
            var start = both || geometry is "leftArrow" or "upArrow" ? tip : 0;
            var end = both || geometry is "rightArrow" or "downArrow" ? tip : 0;
            return vertical ? new(side, start, side, end) : new(start, side, end, side);
        }
    }
}
