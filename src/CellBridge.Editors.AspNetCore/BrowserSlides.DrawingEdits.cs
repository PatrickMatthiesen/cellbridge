using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const int GradientPositionScale = 100_000;

        private void EditDrawingAppearance(Slide slide, BrowserSlideEdit edit)
        {
            if (edit is not { Shape: > 0, X: null, Y: null, Width: null, Height: null,
                    Text: null, Data: null, Color: null, Row: 0, Column: 0, Rows: 1, Columns: 1, Target: null,
                    Positions: null, ChartPoint: null, CornerRadius: null, Rotation: null, TableFormat: null,
                    ChartLabel: null, LineStyle: null, TextBox: null, ChartSeries: null, Crop: null,
                    ExtraProperties: null or { Count: 0 } })
                throw new InvalidDataException("Choose a drawing on the current slide and send one appearance edit.");

            var shape = FindSlideObject(slide, edit.Shape) ?? throw new InvalidDataException(ObjectTargetError);
            var drawing = ReadAppearanceDrawing(slide, shape);
            if (edit.Kind == "flip")
            {
                if (edit is not { Type: "horizontal" or "vertical", Gradient: null })
                    throw new InvalidDataException("Choose a horizontal or vertical flip.");
                if (drawing?.CanFlip != true)
                    throw new InvalidDataException("Choose an unlocked drawing that supports flipping.");
                var axis = edit.Type == "horizontal" ? "flipH" : "flipV";
                var transform = ObjectTransform(shape, isTable: false)!;
                transform.SetAttributeValue(axis, IsOn((string?)transform.Attribute(axis)) ? null : "1");
                MarkChanged(slide.Path);
                return;
            }

            if (edit is not { Type: null, Gradient: { Angle: >= 0 and <= 360, Stops.Length: >= 2 and <= MaxGradientStops } gradient })
                throw new InvalidDataException("Send a linear gradient with an angle from 0 to 360 degrees and 2 to 32 stops.");
            var stops = ReadGradientEditStops(gradient);
            if (drawing?.CanEditGradient != true)
                throw new InvalidDataException("Choose an unlocked shape with an editable fill.");
            if (SetShapeGradient(slide, shape, drawing.Gradient, gradient, stops))
                MarkChanged(slide.Path);
        }

        private BrowserSlideDrawing? ReadAppearanceDrawing(Slide slide, XElement shape)
        {
            if (shape.Name != P + "sp" && shape.Name != P + "pic")
                return null;
            var grouped = shape.Parent != slide.Tree;
            var formatting = ShapeLayout(slide, shape, grouped);
            if (formatting.Bounds is null)
                return null;

            _remainingArtwork = MaxArtwork;
            var incomplete = false;
            var includeTextInsets = shape.Element(P + "txBody") is { } body && HasTextContent(shape, body);
            return ReadDrawing(slide, shape, formatting, project: true, grouped, includeTextInsets, out _, ref incomplete);
        }

        private BrowserSlideDrawing WithAppearanceCapabilities(Slide slide, XElement shape, BrowserSlideDrawing drawing)
        {
            var id = Id(ShapeProperties(shape));
            if (_locked || id is 0 or > int.MaxValue || slide.AmbiguousIds.Contains(id) ||
                !TryReadObjectLocks(shape, out var locks) || HasActiveObjectLocks(locks) ||
                !TryReadGroupParent(slide, shape, out var parent) || parent?.AllowsDrawingEdits == false ||
                OnlyElement(shape, P + "spPr") is not { } properties ||
                ObjectTransform(shape, isTable: false) is not { } transform || !HasValidOrientation(transform) ||
                ReadBounds(transform) is not { } bounds || properties.Element(A + "scene3d") is not null ||
                properties.Element(A + "sp3d") is not null || properties.Element(A + "extLst")?.HasElements == true)
                return drawing;

            var world = parent is null ? null : ReadGroupedShapeTransform(transform, bounds, parent);
            if (parent is not null && (world is null || Math.Abs(parent.Transform.Determinant) < 1e-8))
                return drawing;
            var flipFits = world is null || WithinGroupedFlipBounds(world.Value, bounds);

            var geometries = properties.Elements().Where(element => element.Name == A + "prstGeom" ||
                element.Name == A + "custGeom").Take(2).ToArray();
            if (shape.Name == P + "pic")
                return drawing with { CanFlip = flipFits && drawing.Image is not null &&
                    (geometries.Length == 0 || geometries is [var preset] && preset.Name == A + "prstGeom") &&
                    CanRotatePicture(shape, properties) };

            if (shape.Name != P + "sp" || geometries is not [var geometry] || drawing.Geometry is not { } kind ||
                kind == "line" || kind.StartsWith("bentConnector", StringComparison.Ordinal) ||
                kind.StartsWith("curvedConnector", StringComparison.Ordinal) ||
                geometry.Name == A + "custGeom" && (parent is null || drawing.Paths is not { Length: > 0 }) ||
                properties.Elements().Where(IsFill).Skip(1).Any() || shape.Elements(P + "style").Skip(1).Any() ||
                shape.Element(P + "style")?.Elements(A + "fillRef").Skip(1).Any() == true)
                return drawing;

            var fill = EffectiveShapeFill(slide, shape, properties, out _);
            var isGradient = fill?.Name == A + "gradFill";
            if (isGradient && (drawing.Gradient is null || !IsEditableLinearGradient(fill!)))
                return drawing;

            var hasFillGeometry = drawing.Paths is not { } paths || paths.Any(path => path.Fill);
            return drawing with
            {
                CanEditGradient = hasFillGeometry,
                CanFlip = flipFits && (!isGradient || (string?)fill!.Attribute("rotWithShape") is not ("0" or "false"))
            };
        }

        private XElement? EffectiveShapeFill(Slide slide, XElement shape, XElement properties, out XElement? reference)
        {
            reference = shape.Element(P + "style")?.Element(A + "fillRef");
            return FindFill(properties) ?? ThemeStyle(slide, reference, "fillStyleLst");
        }

        private bool IsEditableLinearGradient(XElement fill)
        {
            if (OnlyElement(fill, A + "lin") is not { HasElements: false } linear ||
                OnlyElement(fill, A + "gsLst") is not { } stops ||
                fill.Elements().Any(child => child != linear && child != stops && child.Name != A + "tileRect") ||
                fill.Elements(A + "tileRect").Skip(1).Any() ||
                fill.Element(A + "tileRect") is { } tile && (tile.HasElements || !HasOnlyAttributes(tile, "l", "t", "r", "b")) ||
                !HasOnlyAttributes(fill, "flip", "rotWithShape") || !HasOnlyAttributes(linear, "ang", "scaled") ||
                !HasOnlyAttributes(stops) || !IsValidFlip((string?)fill.Attribute("rotWithShape")) ||
                !IsValidFlip((string?)linear.Attribute("scaled")))
                return false;

            return stops.Elements().All(stop => stop.Name == A + "gs" && HasOnlyAttributes(stop, "pos") &&
                stop.Elements().Take(2).Count() == 1);
        }

        private static bool HasOnlyAttributes(XElement element, params string[] names) =>
            element.Attributes().All(attribute => attribute.IsNamespaceDeclaration ||
                attribute.Name.Namespace == XNamespace.None && names.Contains(attribute.Name.LocalName, StringComparer.Ordinal));

        private static (int Position, string Color)[] ReadGradientEditStops(BrowserSlideGradient gradient)
        {
            var stops = new (int, string)[gradient.Stops.Length];
            double previous = 0;
            for (var index = 0; index < stops.Length; index++)
            {
                var stop = gradient.Stops[index];
                if (stop is not { Offset: >= 0 and <= 1, Color: { Length: 7 or 9 } color } ||
                    stop.Offset < previous || color[0] != '#' || !IsRgb(color[1..7]) ||
                    color.Length == 9 && (!Uri.IsHexDigit(color[7]) || !Uri.IsHexDigit(color[8])))
                    throw new InvalidDataException("Use ascending stop offsets from 0 to 1 and colors in #RRGGBB or #RRGGBBAA format.");
                stops[index] = (GradientPosition(stop.Offset), NormalizeGradientColor(color));
                previous = stop.Offset;
            }
            return stops;
        }

        private static int GradientPosition(double offset) =>
            (int)Math.Round(offset * GradientPositionScale, MidpointRounding.AwayFromZero);

        private static string NormalizeGradientColor(string color) =>
            (color.Length == 9 && color.EndsWith("ff", StringComparison.OrdinalIgnoreCase) ? color[..7] : color)
                .ToUpperInvariant();

        private bool SetShapeGradient(Slide slide, XElement shape, BrowserSlideGradient? before, BrowserSlideGradient gradient,
            (int Position, string Color)[] stops)
        {
            var angle = (int)Math.Round(gradient.Angle * 60_000, MidpointRounding.AwayFromZero) % GeometryFullTurn;
            var beforeAngle = before is null ? -1 : (int)Math.Round(before.Angle * 60_000);
            if (before is not null && angle == beforeAngle && before.Scaled == gradient.Scaled && stops.SequenceEqual(before.Stops.Select(stop =>
                (GradientPosition(stop.Offset), NormalizeGradientColor(stop.Color)))))
                return false;

            var properties = shape.Element(P + "spPr")!;
            var existing = EffectiveShapeFill(slide, shape, properties, out var reference);
            var updated = before is null ? new XElement(A + "gradFill", new XAttribute("rotWithShape", "1"),
                new XElement(A + "gsLst"), new XElement(A + "lin")) : new XElement(existing!);
            var stopList = updated.Element(A + "gsLst")!;
            XElement[] localStops = before is not null && existing!.Parent == properties
                ? stopList.Elements(A + "gs").OrderBy(stop => Number(stop, "pos")).ToArray() : [];
            stopList.ReplaceNodes(stops.Select((stop, index) => WriteGradientStop(slide, reference, stop, index,
                stops.Length, localStops)));

            var linear = updated.Element(A + "lin")!;
            if (angle != beforeAngle)
                linear.SetAttributeValue("ang", angle);
            if (before is null || gradient.Scaled != before.Scaled)
                linear.SetAttributeValue("scaled", gradient.Scaled ? "1" : "0");
            return SetObjectFill(properties, updated, properties.Elements().FirstOrDefault(element => !IsShapeGeometry(element)));
        }

        private XElement WriteGradientStop(Slide slide, XElement? reference, (int Position, string Color) stop,
            int index, int count, XElement[] localStops)
        {
            // Keep the original theme color and native alpha precision when the rendered color stays the same.
            bool SameColor(XElement native) => DrawingColorValue(slide, native.Elements().First(), reference) is { } color &&
                NormalizeGradientColor(color) == stop.Color;

            var original = localStops.Length == count && SameColor(localStops[index]) ? localStops[index] :
                localStops.FirstOrDefault(native => Number(native, "pos") == stop.Position && SameColor(native));
            if (original is not null)
                return new XElement(A + "gs", new XAttribute("pos", stop.Position), original.Elements().First());

            var alpha = stop.Color.Length == 9
                ? (int)Math.Round(Convert.ToInt32(stop.Color[7..], 16) * GradientPositionScale / 255d) : GradientPositionScale;
            return new XElement(A + "gs", new XAttribute("pos", stop.Position),
                new XElement(A + "srgbClr", new XAttribute("val", stop.Color[1..7]),
                    alpha == GradientPositionScale ? null : new XElement(A + "alpha", new XAttribute("val", alpha))));
        }
    }
}
