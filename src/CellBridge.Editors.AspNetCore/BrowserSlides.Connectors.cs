using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const int DefaultConnectorAdjustment = 50_000;
        // Match the custom path limit of 16 times the local extent on either axis.
        private const int MaxConnectorAdjustment = 16 * 100_000;

        private XElement CreateObjectConnector(uint id, BrowserSlideEdit edit)
        {
            if (edit is not { Shape: null, Text: null, Data: null, Row: 0, Column: 0, Rows: 1, Columns: 1,
                    Target: null, ExtraProperties: null or { Count: 0 } })
                throw new InvalidDataException("Send a connector type, optional bounds, and a stroke color.");
            if (edit.Color is { } color && (color.Length != 7 || color[0] != '#' || !IsRgb(color[1..])))
                throw new InvalidDataException("Use a connector stroke color in #RRGGBB format.");

            var bounds = ObjectBounds(edit, new Bounds(36, 36, 144, 36));
            var transform = NewObjectTransform(bounds);
            if (edit.LineFlip is { } axis)
            {
                if (axis is not ("horizontal" or "vertical" or "both"))
                    throw new InvalidDataException("Use horizontal, vertical, or both for a line flip.");
                if (axis is "horizontal" or "both") transform.SetAttributeValue("flipH", "1");
                if (axis is "vertical" or "both") transform.SetAttributeValue("flipV", "1");
            }
            var stroke = (edit.Color?[1..] ?? "4472C4").ToUpperInvariant();
            return new XElement(P + "cxnSp",
                new XElement(P + "nvCxnSpPr", NewObjectIdentity(id, "Connector"),
                    new XElement(P + "cNvCxnSpPr"), new XElement(P + "nvPr")),
                new XElement(P + "spPr", transform,
                    new XElement(A + "prstGeom", new XAttribute("prst", "straightConnector1"), new XElement(A + "avLst")),
                    new XElement(A + "ln", Emu("w", 2),
                        new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", stroke))),
                        edit.Type == "lineDoubleArrow" ? new XElement(A + "headEnd", new XAttribute("type", "triangle")) : null,
                        edit.Type != "line" ? new XElement(A + "tailEnd", new XAttribute("type", "triangle")) : null)));
        }

        private bool IsEditableStraightConnector(XElement shape, XElement drawing)
        {
            var properties = OnlyElement(shape, P + "spPr");
            var preset = OnlyElement(properties, A + "prstGeom");
            return shape.Parent?.Name == P + "spTree" && drawing.Elements().All(element => element.Name == A + "cxnSpLocks") &&
                properties?.Element(A + "custGeom") is null &&
                (string?)preset?.Attribute("prst") is "line" or "straightConnector1" &&
                TryReadPresetAdjustments(preset, [], []);
        }

        private bool TryReadConnector(XElement? preset, Bounds bounds, bool curved, int segments,
            out BrowserSlidePath[]? paths, ref bool incomplete)
        {
            paths = null;
            var commandCount = curved ? segments : segments + 1;
            if (commandCount > _remainingArtwork)
            {
                incomplete = true;
                return false;
            }

            ReadOnlySpan<string> names = ["adj1", "adj2", "adj3"];
            Span<int?> adjustments = stackalloc int?[3];
            if (!TryReadPresetAdjustments(preset, names[..(segments - 2)], adjustments) ||
                OutOfRange(adjustments[0]) || OutOfRange(adjustments[1]) || OutOfRange(adjustments[2]))
            {
                incomplete = true;
                adjustments.Clear();
            }

            var (w, h) = (bounds.Width, bounds.Height);
            var x1 = Position(w, adjustments[0]);
            var y = Position(h, adjustments[1]);
            var x2 = Position(w, adjustments[2]);
            ReadOnlySpan<(double X, double Y)> corners = segments switch
            {
                2 => [(0, 0), (w, 0), (w, h)],
                3 => [(0, 0), (x1, 0), (x1, h), (w, h)],
                4 => [(0, 0), (x1, 0), (x1, y), (w, y), (w, h)],
                _ => [(0, 0), (x1, 0), (x1, y), (x2, y), (x2, h), (w, h)]
            };
            var outline = new PresetOutline();
            outline.Move(0, 0);
            if (curved)
                WriteCurvedConnector(outline, corners);
            else
                foreach (var (x, lineY) in corners[1..])
                    outline.Line(x, lineY);
            outline.Finish(fill: false);
            _remainingArtwork -= outline.Commands;
            paths = outline.Paths.ToArray();
            return true;

            static bool OutOfRange(int? adjustment) => adjustment is < -MaxConnectorAdjustment or > MaxConnectorAdjustment;
            static double Position(double extent, int? adjustment) =>
                extent * (adjustment ?? DefaultConnectorAdjustment) / 100_000;
        }

        private static void WriteCurvedConnector(PresetOutline outline, ReadOnlySpan<(double X, double Y)> corners)
        {
            // In ECMA-376 Part 1 presetShapeDefinitions.xml, curves meet at leg midpoints.
            // Each control point is halfway between its curve endpoint and the shared corner.
            var start = corners[0];
            for (var i = 1; i < corners.Length - 1; i++)
            {
                var corner = corners[i];
                var end = i == corners.Length - 2 ? corners[^1] : Midpoint(corner, corners[i + 1]);
                var first = Midpoint(start, corner);
                var second = Midpoint(corner, end);
                outline.Cubic(first.X, first.Y, second.X, second.Y, end.X, end.Y);
                start = end;
            }

            static (double X, double Y) Midpoint((double X, double Y) a, (double X, double Y) b) =>
                ((a.X + b.X) / 2, (a.Y + b.Y) / 2);
        }
    }
}
