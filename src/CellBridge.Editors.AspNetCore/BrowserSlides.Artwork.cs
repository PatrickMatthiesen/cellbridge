using System.Globalization;
using System.Text;
using System.Text.Json.Serialization;
using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserSlideMatrix(double A, double B, double C, double D);
[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
[JsonNumberHandling(JsonNumberHandling.Strict)]
internal sealed record BrowserSlideGradient([property: JsonRequired] double Angle, [property: JsonRequired] bool Scaled,
    [property: JsonRequired] BrowserSlideGradientStop[] Stops);

[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
[JsonNumberHandling(JsonNumberHandling.Strict)]
internal sealed record BrowserSlideGradientStop([property: JsonRequired] double Offset, [property: JsonRequired] string Color);
internal sealed record BrowserSlidePath(string Data, bool Fill, bool Stroke);

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const int MaxGroupDepth = 12;
        private const int MaxArtwork = 32_768;
        private const int MaxGradientStops = 32;
        private const int MaxPaths = 32;
        private const int MaxPathCommands = 512;
        private int _remainingArtwork;

        private sealed record GroupFrame(ArtworkTransform Transform, uint[] Path, bool Locked,
            bool MoveLocked, bool ResizeLocked, bool AllowsDrawingEdits);

        private readonly record struct ArtworkTransform(BrowserSlideMatrix Matrix, double X, double Y)
        {
            public double Determinant => Matrix.A * Matrix.D - Matrix.B * Matrix.C;

            public ArtworkTransform Compose(ArtworkTransform child)
            {
                var (a, b, c, d) = Matrix;
                var (e, f, g, h) = child.Matrix;
                return new(new(a * e + c * f, b * e + d * f, a * g + c * h, b * g + d * h),
                    X + a * child.X + c * child.Y, Y + b * child.X + d * child.Y);
            }
        }

        private GroupFrame? ReadGroupFrame(Slide slide, XElement group, GroupFrame? parent)
        {
            var id = Id(ShapeProperties(group));
            var nonVisual = OnlyElement(group, P + "nvGrpSpPr");
            var drawing = OnlyElement(nonVisual, P + "cNvGrpSpPr");
            if (group.Name != P + "grpSp" || id == 0 || slide.AmbiguousIds.Contains(id) ||
                drawing is null || OnlyElement(nonVisual, P + "nvPr") is null ||
                IsHidden(group) || !IsValidFlip((string?)ShapeProperties(group)?.Attribute("hidden")) ||
                parent?.Path.Length >= MaxGroupDepth ||
                ReadGroupTransform(group, parent?.Transform) is not { } transform)
                return null;

            var locks = OnlyElement(drawing, A + "grpSpLocks");
            var ambiguousLocks = locks is null && drawing.Element(A + "grpSpLocks") is not null;
            var locked = parent?.Locked == true || ambiguousLocks ||
                HasObjectLock(locks, "noSelect") || HasObjectLock(locks, "noDrilldown");
            var properties = OnlyElement(group, P + "grpSpPr")!;
            var allowsDrawingEdits = parent?.AllowsDrawingEdits != false && !ambiguousLocks && !HasActiveObjectLocks(locks) &&
                properties.Element(A + "effectLst")?.HasElements != true && properties.Element(A + "effectDag") is null &&
                properties.Element(A + "scene3d") is null && properties.Element(A + "extLst")?.HasElements != true;
            return new GroupFrame(transform, [.. (parent?.Path ?? []), id], locked,
                parent?.MoveLocked == true || HasObjectLock(locks, "noMove"),
                parent?.ResizeLocked == true || HasObjectLock(locks, "noResize") || HasObjectLock(locks, "noChangeAspect"),
                allowsDrawingEdits);
        }

        private bool TryReadGroupParent(Slide slide, XElement shape, out GroupFrame? parent)
        {
            parent = null;
            var ancestors = shape.Ancestors().TakeWhile(element => element != slide.Tree).Reverse();
            foreach (var group in ancestors)
            {
                parent = ReadGroupFrame(slide, group, parent);
                if (parent is null)
                    return false;
            }
            return true;
        }

        private ArtworkTransform? ReadGroupedShapeTransform(XElement? transform, Bounds bounds, GroupFrame group)
        {
            if (!HasValidOrientation(transform))
                return null;
            var world = group.Transform.Compose(Orient(transform, bounds, 1, 1, bounds.Width / 2, bounds.Height / 2));
            return WithinArtworkBounds(world, bounds.Width, bounds.Height) ? world : null;
        }

        private ArtworkTransform? ReadGroupTransform(XElement group, ArtworkTransform? parent)
        {
            var transform = OnlyElement(OnlyElement(group, P + "grpSpPr"), A + "xfrm");
            var offset = OnlyElement(transform, A + "chOff");
            var extent = OnlyElement(transform, A + "chExt");
            if (!HasValidOrientation(transform) || ReadBounds(transform) is not { } bounds ||
                Number(offset, "x") is not { } x || Number(offset, "y") is not { } y ||
                Number(extent, "cx") is not (> 0 and { } width) || Number(extent, "cy") is not (> 0 and { } height))
                return null;

            var sx = bounds.Width * EmuPerPoint / width;
            var sy = bounds.Height * EmuPerPoint / height;
            // Map the child frame to the group rectangle before applying the group flip and rotation.
            var local = Orient(transform, bounds, sx, sy, (x + width / 2d) / EmuPerPoint, (y + height / 2d) / EmuPerPoint);
            var world = parent?.Compose(local) ?? local;
            var childFrame = world.Compose(new(new(1, 0, 0, 1), x / EmuPerPoint, y / EmuPerPoint));
            return WithinArtworkBounds(childFrame, width / EmuPerPoint, height / EmuPerPoint) ? world : null;
        }

        private bool HasValidOrientation(XElement? transform) => transform is not null &&
            (transform.Attribute("rot") is null || Number(transform, "rot") is not null) &&
            IsValidFlip((string?)transform.Attribute("flipH")) && IsValidFlip((string?)transform.Attribute("flipV"));

        private static bool IsValidFlip(string? value) => value is null or "0" or "1" or "false" or "true";

        private ArtworkTransform Orient(XElement? transform, Bounds bounds, double sx, double sy, double cx, double cy)
        {
            var (sin, cos) = Math.SinCos((Number(transform, "rot") ?? 0) * (Math.PI / 10_800_000));
            if (IsOn((string?)transform?.Attribute("flipH")))
                sx = -sx;
            if (IsOn((string?)transform?.Attribute("flipV")))
                sy = -sy;
            var matrix = new BrowserSlideMatrix(cos * sx, sin * sx, -sin * sy, cos * sy);
            return new(matrix, bounds.X + bounds.Width / 2 - matrix.A * cx - matrix.C * cy,
                bounds.Y + bounds.Height / 2 - matrix.B * cx - matrix.D * cy);
        }

        private bool WithinArtworkBounds(ArtworkTransform transform, double width, double height)
        {
            var (a, b, c, d) = transform.Matrix;
            var limit = Math.Max(_width, _height) * 64;
            return Math.Abs(transform.X) + Math.Abs(a * width) + Math.Abs(c * height) <= limit &&
                Math.Abs(transform.Y) + Math.Abs(b * width) + Math.Abs(d * height) <= limit &&
                Math.Abs(a) + Math.Abs(b) + Math.Abs(c) + Math.Abs(d) <= 1024;
        }

        private bool WithinGroupedFlipBounds(ArtworkTransform world, Bounds bounds)
        {
            // Both axes reflect around the same center. Bound the largest origin offset across all four orientations.
            var (a, b, c, d) = world.Matrix;
            var x = Math.Abs(world.X + (a * bounds.Width + c * bounds.Height) / 2) +
                (Math.Abs(a * bounds.Width) + Math.Abs(c * bounds.Height)) / 2;
            var y = Math.Abs(world.Y + (b * bounds.Width + d * bounds.Height) / 2) +
                (Math.Abs(b * bounds.Width) + Math.Abs(d * bounds.Height)) / 2;
            return WithinArtworkBounds(world with { X = x, Y = y }, bounds.Width, bounds.Height);
        }

        private (string? Color, BrowserSlideGradient? Gradient) ReadPaint(
            Slide slide, XElement? fill, XElement? reference, bool allowNonRotating, ref bool incomplete)
        {
            if (fill?.Name != A + "gradFill")
            {
                var color = DrawingColor(slide, fill, reference);
                incomplete |= color is null && fill is not null && fill.Name != A + "noFill";
                return (color, null);
            }

            var stops = new List<BrowserSlideGradientStop>();
            var linear = fill.Element(A + "lin");
            var angle = Number(linear, "ang") ?? 0;
            var supported = linear is not null && fill.Element(A + "path") is null &&
                (linear.Attribute("ang") is null || Number(linear, "ang") is >= 0 and < 21_600_000) &&
                (fill.Element(A + "tileRect") is not { } tile || tile.Attributes().All(attribute =>
                    attribute.IsNamespaceDeclaration || attribute.Value is "0" or "0%")) &&
                (string?)fill.Attribute("flip") is null or "none" &&
                (allowNonRotating || (string?)fill.Attribute("rotWithShape") is not ("0" or "false" or "off"));
            foreach (var stop in fill.Element(A + "gsLst")?.Elements(A + "gs").Take(MaxGradientStops + 1) ?? [])
            {
                if (stops.Count == MaxGradientStops || _remainingArtwork <= 0)
                {
                    supported = false;
                    break;
                }
                _remainingArtwork--;
                if (Number(stop, "pos") is not (>= 0 and <= 100_000 and { } position) ||
                    DrawingColorValue(slide, stop.Elements().FirstOrDefault(), reference) is not { } color)
                {
                    supported = false;
                    continue;
                }
                stops.Add(new(position / 100_000d, color));
            }
            if (!supported || stops.Count < 2)
            {
                incomplete = true;
                return (stops.FirstOrDefault()?.Color, null);
            }
            return (null, new(angle / 60_000d, IsOn((string?)linear?.Attribute("scaled")),
                stops.OrderBy(stop => stop.Offset).ToArray()));
        }

        private BrowserSlidePath[]? ReadPaths(XElement geometry, Bounds bounds, Dictionary<string, string?>? guides,
            ref bool incomplete)
        {
            var result = new List<BrowserSlidePath>();
            var paths = geometry.Element(A + "pathLst")?.Elements(A + "path").Take(MaxPaths + 1) ?? [];
            var count = 0;
            foreach (var path in paths)
            {
                if (++count > MaxPaths || _remainingArtwork <= 0)
                {
                    incomplete = true;
                    break;
                }
                if (ReadPath(path, bounds, guides) is { } projected)
                    result.Add(projected);
                else
                    incomplete = true;
            }
            incomplete |= result.Count == 0;
            return result.Count == 0 ? null : result.ToArray();
        }

        private BrowserSlidePath? ReadPath(XElement path, Bounds bounds, Dictionary<string, string?>? guides)
        {
            var width = path.Attribute("w") is null ? bounds.Width * EmuPerPoint : Number(path, "w") ?? -1;
            var height = path.Attribute("h") is null ? bounds.Height * EmuPerPoint : Number(path, "h") ?? -1;
            var fill = (string?)path.Attribute("fill");
            if (width <= 0 || height <= 0 || fill is not (null or "norm" or "none"))
                return null;

            var sx = bounds.Width / width;
            var sy = bounds.Height / height;
            GeometryGuideResolver? resolver = null;
            var data = new StringBuilder();
            var current = (X: 0d, Y: 0d);
            var subpathStart = current;
            var count = 0;
            foreach (var command in path.Elements())
            {
                if (++count > MaxPathCommands || _remainingArtwork <= 0 || command.Name.Namespace != A)
                    return null;
                _remainingArtwork--;
                if (command.Name == A + "arcTo")
                {
                    if (count == 1 || !AppendArc(command))
                        return null;
                    continue;
                }

                var (verb, points) = command.Name.LocalName switch
                {
                    "moveTo" => ('M', 1),
                    "lnTo" => ('L', 1),
                    "quadBezTo" => ('Q', 2),
                    "cubicBezTo" => ('C', 3),
                    "close" => ('Z', 0),
                    _ => ('\0', -1)
                };
                if (points < 0 || count == 1 && verb != 'M')
                    return null;

                data.Append(verb);
                foreach (var point in command.Elements())
                {
                    if (--points < 0 || point.Name != A + "pt" || Value(point, "x") is not { } x ||
                        Value(point, "y") is not { } y || !WithinPathBounds(x, y))
                        return null;
                    data.Append(CultureInfo.InvariantCulture, $"{x * sx:0.######} {y * sy:0.######} ");
                    current = (x, y);
                }
                if (points != 0)
                    return null;
                if (verb == 'M')
                    subpathStart = current;
                else if (verb == 'Z')
                    current = subpathStart;
            }
            return count > 0 ? new(data.ToString(), fill != "none", (string?)path.Attribute("stroke") is not
                ("0" or "false" or "off")) : null;

            double? Value(XElement element, string name) =>
                Number(element, name) ?? (resolver ??= new(this, guides, width, height)).Resolve((string?)element.Attribute(name));

            bool WithinPathBounds(double x, double y) =>
                Math.Abs(x / width) <= MaxGeometryExtentRatio && Math.Abs(y / height) <= MaxGeometryExtentRatio;

            bool AppendArc(XElement command)
            {
                if (command.HasElements ||
                    Value(command, "wR") is not (> 0 and { } radiusX) ||
                    Value(command, "hR") is not (> 0 and { } radiusY) ||
                    Value(command, "stAng") is not { } startAngle ||
                    Value(command, "swAng") is not (>= -GeometryFullTurn and <= GeometryFullTurn and { } sweep))
                    return false;

                startAngle %= GeometryFullTurn;
                var start = Offset(startAngle);
                var center = (X: current.X - start.X, Y: current.Y - start.Y);
                if (!WithinPathBounds(Math.Abs(center.X) + radiusX, Math.Abs(center.Y) + radiusY))
                    return false;
                if (sweep == 0)
                    return true;

                var svgRadiusX = radiusX * sx;
                var svgRadiusY = radiusY * sy;
                var direction = sweep > 0 ? 1 : 0;
                if (Math.Abs(sweep) == GeometryFullTurn)
                {
                    // An SVG arc with matching endpoints is omitted. Draw two halves.
                    AppendSegment(center.X - start.X, center.Y - start.Y, 0);
                    AppendSegment(current.X, current.Y, 0);
                    return true;
                }

                var end = Offset(startAngle + sweep);
                current = (center.X + end.X, center.Y + end.Y);
                AppendSegment(current.X, current.Y, Math.Abs(sweep) > GeometryHalfTurn ? 1 : 0);
                return true;

                (double X, double Y) Offset(double angle)
                {
                    // DrawingML angles describe rays from the center in path coordinates.
                    // Intersect the ray with the ellipse before applying the path scale.
                    var (sin, cos) = double.SinCosPi(angle / GeometryHalfTurn);
                    var x = radiusY * cos;
                    var y = radiusX * sin;
                    var length = double.Hypot(x, y);
                    return (radiusX * (x / length), radiusY * (y / length));
                }

                void AppendSegment(double x, double y, int large) =>
                    data.Append(CultureInfo.InvariantCulture,
                        $"A{svgRadiusX:0.######} {svgRadiusY:0.######} 0 {large} {direction} {x * sx:0.######} {y * sy:0.######} ");
            }
        }
    }
}
