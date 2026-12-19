using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const int DefaultConnectorAdjustment = 50_000;
        // Match the custom path limit of 16 times the local extent on either axis.
        private const int MaxConnectorAdjustment = 16 * 100_000;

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
