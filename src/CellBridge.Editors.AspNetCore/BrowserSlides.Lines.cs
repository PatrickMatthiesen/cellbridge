using System.Text.Json.Serialization;
using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
[JsonNumberHandling(JsonNumberHandling.Strict)]
internal sealed record BrowserSlideLineStyle(double? Width = null, string? Dash = null, string? Head = null,
    string? Tail = null);

[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
[JsonNumberHandling(JsonNumberHandling.Strict)]
internal sealed record BrowserSlideLineEndpoint([property: JsonRequired] string End,
    [property: JsonRequired] double X, [property: JsonRequired] double Y);

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const double MaxStrokeWidth = 1584;

        private static bool IsLineInsertType(string? type) => type is "line" or "lineArrow" or "lineDoubleArrow";

        private static bool IsStraightLinePreset(XElement? preset) =>
            (string?)preset?.Attribute("prst") is "line" or "straightConnector1";

        private bool HasStraightLinePreset(XElement shape) =>
            shape.Elements(P + "spPr").Elements(A + "prstGeom").Any(IsStraightLinePreset);

        private bool IsSupportedStraightLine(XElement shape)
        {
            if (shape.Name == P + "cxnSp")
                return OnlyElement(OnlyElement(shape, P + "nvCxnSpPr"), P + "cNvCxnSpPr") is { } drawing &&
                    IsEditableStraightConnector(shape, drawing);
            if (shape.Name != P + "sp")
                return false;
            var properties = OnlyElement(shape, P + "spPr");
            var preset = OnlyElement(properties, A + "prstGeom");
            return IsStraightLinePreset(preset) && properties!.Element(A + "custGeom") is null &&
                TryReadPresetAdjustments(preset, [], []);
        }

        private XElement? EditableStraightLineProperties(Slide slide, XElement shape)
        {
            var transform = ObjectTransform(shape, isTable: false);
            return !_locked && IsSupportedStraightLine(shape) && IsUnlockedTopLevelObject(slide, shape) &&
                HasValidOrientation(transform) && ReadBounds(transform, allowFlatLine: true) is not null
                ? OnlyElement(shape, P + "spPr") : null;
        }

        private (XElement Transform, Bounds Bounds, GroupFrame? Parent)? EditableLineEndpointTransform(Slide slide, XElement shape)
        {
            if (_locked || slide.AmbiguousIds.Contains(Id(ShapeProperties(shape))) ||
                !IsSupportedStraightLine(shape) || !TryReadGroupParent(slide, shape, out var parent) ||
                !TryReadSlideObjectLocks(slide, shape, out var locks) ||
                HasObjectLock(locks, "noMove") || HasObjectLock(locks, "noResize") ||
                HasObjectLock(locks, "noChangeAspect") || HasObjectLock(locks, "noRot") ||
                HasObjectLock(locks, "noEditPoints") ||
                parent is not null && GroupObjectTransform(parent, locks, isTable: false)?.CanResize != true ||
                ObjectTransform(shape, isTable: false) is not { } transform || !HasValidOrientation(transform) ||
                ReadBounds(transform, allowFlatLine: true) is not { } bounds)
                return null;
            return (transform, bounds, parent);
        }

        private void EditLineEndpoint(Slide slide, BrowserSlideEdit edit)
        {
            if (edit is not { Shape: > 0, LineEndpoint: { End: "start" or "end" } endpoint,
                    X: null, Y: null, Width: null, Height: null, Type: null, Text: null, Data: null, Color: null,
                    Row: 0, Column: 0, Rows: 1, Columns: 1, Target: null, ExtraProperties: null or { Count: 0 } } ||
                !(endpoint.X >= 0 && endpoint.X <= _width && endpoint.Y >= 0 && endpoint.Y <= _height))
                throw new InvalidDataException("Send a straight line endpoint and coordinates inside the slide.");
            if (FindSlideObject(slide, edit.Shape) is not { } shape ||
                EditableLineEndpointTransform(slide, shape) is not { } line)
                throw new InvalidDataException("Choose a straight line that permits endpoint editing.");

            var (transform, before, parent) = line;
            var orientation = Orient(transform, before, 1, 1, before.Width / 2, before.Height / 2);
            var (a, b, c, d) = orientation.Matrix;
            var moveStart = endpoint.End == "start";
            var anchorX = orientation.X + (moveStart ? a * before.Width + c * before.Height : 0);
            var anchorY = orientation.Y + (moveStart ? b * before.Width + d * before.Height : 0);
            var (targetX, targetY) = (endpoint.X, endpoint.Y);
            if (parent is not null)
            {
                var world = parent.Transform;
                (targetX, targetY) = InverseVector(world, targetX - world.X, targetY - world.Y);
            }

            var direction = moveStart ? -1 : 1;
            var (localX, localY) = InverseVector(orientation, direction * (targetX - anchorX), direction * (targetY - anchorY));
            var width = Math.Abs(localX);
            var height = Math.Abs(localY);
            if (!ValidObjectExtents(width, height, allowFlatLine: true))
                throw new InvalidDataException("Keep the line endpoints apart and within the browser's slide limits.");

            // Round the new extents before positioning the frame around the fixed endpoint.
            width = Math.Round(width * EmuPerPoint) / EmuPerPoint;
            height = Math.Round(height * EmuPerPoint) / EmuPerPoint;
            var reverseX = width > 0 && localX < 0;
            var reverseY = height > 0 && localY < 0;
            var vx = (reverseX ? -a : a) * width + (reverseY ? -c : c) * height;
            var vy = (reverseX ? -b : b) * width + (reverseY ? -d : d) * height;
            var after = new Bounds(anchorX + (direction * vx - width) / 2, anchorY + (direction * vy - height) / 2, width, height);
            if (!ValidCoordinate(after.X, isExtent: false) || !ValidCoordinate(after.Y, isExtent: false))
                throw new InvalidDataException(ObjectTargetError);
            if (parent is null)
                ValidateObjectBounds(after, allowFlatLine: true);

            var changed = SetObjectBounds(transform, before, after, canMove: true, canResize: true);
            if (reverseX) ReverseFlip("flipH");
            if (reverseY) ReverseFlip("flipV");
            if (parent is not null &&
                ReadGroupedShapeTransform(transform, ReadObjectTransform(shape, isTable: false).Bounds, parent) is null)
                throw new InvalidDataException(ObjectTargetError);
            if (changed || reverseX || reverseY)
                MarkChanged(slide.Path);

            void ReverseFlip(string attribute) =>
                transform.SetAttributeValue(attribute, IsOn((string?)transform.Attribute(attribute)) ? null : "1");

            static (double X, double Y) InverseVector(ArtworkTransform transform, double x, double y)
            {
                var (a, b, c, d) = transform.Matrix;
                return ((d * x - c * y) / transform.Determinant, (a * y - b * x) / transform.Determinant);
            }
        }

        private bool CanEditLineStyle(XElement properties) =>
            properties.Elements(A + "ln").Take(2).ToArray() switch
            {
                [] => true,
                [var line] => line.Elements().Count(IsLineDash) <= 1 &&
                    line.Elements(A + "headEnd").Count() <= 1 && line.Elements(A + "tailEnd").Count() <= 1,
                _ => false
            };

        private XElement? EditableShapeOutlineProperties(Slide slide, XElement shape, BrowserSlideDrawing? drawing = null)
        {
            if (_locked || shape.Name != P + "sp" || !IsUnlockedTopLevelObject(slide, shape) ||
                OnlyElement(shape, P + "spPr") is not { } properties ||
                OnlyElement(properties, A + "prstGeom") is null || properties.Element(A + "custGeom") is not null ||
                properties.Element(A + "scene3d") is not null || properties.Element(A + "sp3d") is not null ||
                properties.Element(A + "extLst")?.HasElements == true ||
                ObjectTransform(shape, isTable: false) is not { } transform ||
                !HasValidOrientation(transform) || ReadBounds(transform) is null || !CanEditLineStyle(properties) ||
                properties.Element(A + "ln")?.Elements().Where(IsFill).Skip(1).Any() == true)
                return null;

            if (drawing is null)
            {
                _remainingArtwork = MaxArtwork;
                var incomplete = false;
                drawing = ReadDrawingArtwork(slide, shape, ShapeLayout(slide, shape, grouped: false),
                    project: false, grouped: false, includeTextInsets: false, out _, ref incomplete);
                if (incomplete)
                    return null;
            }

            // A colored outline remains editable at zero width so the width can be restored.
            return drawing is { Geometry: { } geometry, Stroke: { } stroke } &&
                geometry != "line" && !geometry.StartsWith("bentConnector", StringComparison.Ordinal) &&
                !geometry.StartsWith("curvedConnector", StringComparison.Ordinal) &&
                (stroke.Length != 9 || !stroke.EndsWith("00", StringComparison.Ordinal)) ? properties : null;
        }

        private void EditLineStyle(Slide slide, BrowserSlideEdit edit)
        {
            if (edit is not { Shape: > 0, LineStyle: { } style, X: null, Y: null, Width: null, Height: null,
                    Type: null, Text: null, Data: null, Color: null, Row: 0, Column: 0, Rows: 1, Columns: 1,
                    Target: null, Positions: null, ChartPoint: null, ExtraProperties: null or { Count: 0 } } ||
                style is { Width: null, Dash: null, Head: null, Tail: null })
                throw new InvalidDataException("Send a line or shape and at least one of width, dash, head, or tail.");
            if (style.Width is { } width && (!double.IsFinite(width) || width < 0 || width > MaxStrokeWidth))
                throw new InvalidDataException("Use a line width from 0 to 1,584 points.");
            if (style.Dash is not (null or "solid" or "dot" or "dash" or "lgDash" or "dashDot" or "lgDashDot" or
                "lgDashDotDot" or "sysDash" or "sysDot" or "sysDashDot" or "sysDashDotDot"))
                throw new InvalidDataException("Choose a supported line dash.");
            if (!IsLineEndType(style.Head) || !IsLineEndType(style.Tail))
                throw new InvalidDataException("Choose a supported line arrowhead.");

            const string targetError = "Choose an editable top-level line or shape outline to style.";
            var shape = FindSlideObject(slide, edit.Shape) ?? throw new InvalidDataException(targetError);
            var editArrowheads = style is { Head: not null } or { Tail: not null };
            var properties = EditableStraightLineProperties(slide, shape);
            if (properties is null && !editArrowheads)
                properties = EditableShapeOutlineProperties(slide, shape);
            if (properties is null || !CanEditLineStyle(properties))
                throw new InvalidDataException(editArrowheads
                    ? "Choose an editable top-level straight line to style arrowheads." : targetError);

            var original = properties.Element(A + "ln");
            var line = original is null ? new XElement(A + "ln") : new XElement(original);
            if (style.Width is { } points)
                line.SetAttributeValue("w", Emu("w", points).Value);
            if (style.Dash is { } dash)
                SetLineDash(line, dash);
            SetLineEnd(line, "headEnd", style.Head);
            SetLineEnd(line, "tailEnd", style.Tail);

            if (original is null)
                InsertShapeOutline(properties, line);
            else if (!XNode.DeepEquals(original, line))
                original.ReplaceWith(line);
            else
                return;
            MarkChanged(slide.Path);
        }

        private static bool IsLineEndType(string? type) =>
            type is null or "none" or "triangle" or "stealth" or "diamond" or "oval" or "arrow";

        private bool IsLineDash(XElement element) =>
            element.Name == A + "prstDash" || element.Name == A + "custDash";

        private void SetLineDash(XElement line, string dash)
        {
            if (line.Element(A + "prstDash") is { } preset)
            {
                preset.SetAttributeValue("val", dash);
                return;
            }
            preset = new XElement(A + "prstDash", new XAttribute("val", dash));
            if (line.Element(A + "custDash") is { } custom)
                custom.ReplaceWith(preset);
            else
                InsertBeforeOrAppend(line, preset, line.Elements().FirstOrDefault(element => !IsFill(element)));
        }

        private void SetLineEnd(XElement line, string name, string? type)
        {
            if (type is null)
                return;
            if (line.Element(A + name) is { } end)
                end.SetAttributeValue("type", type);
            else
                InsertBeforeOrAppend(line, new XElement(A + name, new XAttribute("type", type)),
                    (name == "headEnd" ? line.Element(A + "tailEnd") : null) ?? line.Element(A + "extLst"));
        }
    }
}
