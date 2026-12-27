using System.Text.Json.Serialization;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Client;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserSlideDrawing(string? Geometry, string? Fill, string? Stroke, double StrokeWidth,
    double Rotation, bool FlipHorizontal, bool FlipVertical, int? Image, BrowserSlideCrop? Crop,
    string? Dash, double[]? CustomDash, string? Head, string? Tail,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlideGradient? Gradient = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlidePath[]? Paths = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] double? CornerRadius = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanRotate = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanCopyLine = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanEditLineStyle = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanEditPicture = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? AltText = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanEditGradient = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanFlip = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanEditLineEndpoints = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool CanResizeLineAlongAxis = false);

[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
[JsonNumberHandling(JsonNumberHandling.Strict)]
internal sealed record BrowserSlideCrop([property: JsonRequired] double Left, [property: JsonRequired] double Top,
    [property: JsonRequired] double Right, [property: JsonRequired] double Bottom);
internal sealed record BrowserSlideTextBox(double Left, double Top, double Right, double Bottom, string? Anchor,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] bool? Wrap = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] double? LeftInset = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] double? TopInset = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] double? RightInset = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] double? BottomInset = null);

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const long MaxProjectedImages = OfficeImageMetadata.MaxBytes;
        private readonly Dictionary<ImagePart, int?> _imageIndexes = [];
        private readonly HashSet<ImagePart> _editablePictureImages = [];
        private readonly List<BrowserImage> _images = [];
        private long _remainingImageBytes = MaxProjectedImages;

        private (string? Color, BrowserSlideGradient? Gradient) ReadBackground(Slide slide, out bool incomplete)
        {
            var background = slide.Tree.Parent!.Element(P + "bg");
            if (background is null && slide.Layout is { } layout)
            {
                background = Root(layout.Path, P + "sldLayout").Element(P + "cSld")?.Element(P + "bg");
                if (background is null && layout.MasterPath is { } master)
                    background = Root(master, P + "sldMaster").Element(P + "cSld")?.Element(P + "bg");
            }

            var reference = background?.Element(P + "bgRef");
            var fill = FindFill(background?.Element(P + "bgPr")) ?? ThemeStyle(slide, reference, "fillStyleLst");
            incomplete = background is not null && fill is null;
            return ReadPaint(slide, fill, reference, allowNonRotating: true, ref incomplete);
        }

        private BrowserSlideDrawing? ReadDrawing(Slide slide, XElement shape, ShapeFormatting formatting,
            bool project, bool grouped, bool includeTextInsets, out TextInsets textInsets, ref bool incomplete)
        {
            var drawingIncomplete = false;
            var drawing = ReadDrawingArtwork(slide, shape, formatting, project, grouped, includeTextInsets, out textInsets,
                ref drawingIncomplete);
            incomplete |= drawingIncomplete;
            if (!project || drawing is null)
                return drawing;
            if (drawing.Geometry == "line" && ReadLineResize(slide, shape) is { } resize)
                drawing = drawing with { CanEditLineEndpoints = !resize.AlongAxis, CanResizeLineAlongAxis = resize.AlongAxis };
            if (drawingIncomplete)
                return drawing;
            drawing = WithAppearanceCapabilities(slide, shape, drawing);
            if (grouped)
                return drawing;
            if (shape.Name == P + "pic" && ReadEditablePicture(slide, shape) is not null)
                drawing = drawing with { CanEditPicture = true };
            if (drawing.Geometry == "line" && EditableStraightLineProperties(slide, shape) is { } properties)
                return drawing with { CanCopyLine = true, CanEditLineStyle = CanEditLineStyle(properties) };
            if (EditableShapeOutlineProperties(slide, shape, drawing) is not null)
                drawing = drawing with { CanEditLineStyle = true };
            return CanRotateDrawing(slide, shape, drawing) ? drawing with { CanRotate = true } : drawing;
        }

        private BrowserSlideDrawing? ReadDrawingArtwork(Slide slide, XElement shape, ShapeFormatting formatting,
            bool project, bool grouped, bool includeTextInsets, out TextInsets textInsets, ref bool incomplete)
        {
            textInsets = default;
            var properties = shape.Element(P + "spPr");
            var transform = formatting.Transform;
            var rotation = (Number(transform, "rot") ?? 0) / 60_000d;
            var flipHorizontal = IsOn((string?)transform?.Attribute("flipH"));
            var flipVertical = IsOn((string?)transform?.Attribute("flipV"));
            if (shape.Name == P + "pic")
            {
                var picture = shape.Element(P + "blipFill");
                var image = project ? ReadImage(slide, picture?.Element(A + "blip")) : null;
                incomplete |= image is null || picture?.Element(A + "tile") is not null ||
                    picture?.Element(A + "blip")?.Elements().Any(element => element.Name != A + "extLst") == true;
                var source = picture?.Element(A + "srcRect");
                var crop = new BrowserSlideCrop(Fraction(source, "l"), Fraction(source, "t"),
                    Fraction(source, "r"), Fraction(source, "b"));
                if (crop.Left + crop.Right >= 1 || crop.Top + crop.Bottom >= 1)
                {
                    incomplete = true;
                    return null;
                }
                var description = (string?)ShapeProperties(shape)?.Attribute("descr");
                return image is null ? null : new(null, null, null, 0, rotation, flipHorizontal, flipVertical,
                    image, crop, null, null, null, null,
                    AltText: description is { Length: <= MaxPictureAltText } ? description : null);
            }

            XElement?[] shapeProperties = [properties, formatting.Layout?.Element(P + "spPr"),
                formatting.Master?.Element(P + "spPr")];
            var geometryElement = shapeProperties.Select(element => element?.Element(A + "prstGeom") ??
                element?.Element(A + "custGeom")).FirstOrDefault(element => element is not null);
            var geometry = "custom";
            var bounds = formatting.Bounds!;
            BrowserSlidePath[]? paths;
            if (geometryElement?.Name == A + "custGeom")
            {
                var guides = ReadGeometryGuides(geometryElement, ref incomplete);
                paths = ReadPaths(geometryElement, bounds, guides, ref incomplete);
                if (includeTextInsets)
                    textInsets = ReadCustomTextInsets(geometryElement, bounds, guides, ref incomplete);
            }
            else
            {
                if (!TryReadPreset(geometryElement, shape.Name == P + "cxnSp", bounds, out geometry, out paths, ref incomplete))
                    return null;
                if (includeTextInsets)
                    textInsets = ReadPresetTextInsets(geometryElement, geometry, bounds);
            }

            var style = shape.Element(P + "style") ?? formatting.Layout?.Element(P + "style") ??
                formatting.Master?.Element(P + "style");
            var fillRef = style?.Element(A + "fillRef");
            var fill = shapeProperties.Select(FindFill).FirstOrDefault(element => element is not null) ??
                ThemeStyle(slide, fillRef, "fillStyleLst");
            var (fillColor, gradient) = ReadPaint(slide, fill, fillRef,
                !grouped && rotation == 0 && !flipHorizontal && !flipVertical, ref incomplete);
            var lineRef = style?.Element(A + "lnRef");
            var line = shapeProperties.Select(element => element?.Element(A + "ln")).FirstOrDefault(element => element is not null);
            var themeLine = ThemeStyle(slide, lineRef, "lnStyleLst");
            var lineFill = FindFill(line) ?? FindFill(themeLine);
            var stroke = DrawingColor(slide, lineFill, lineRef);
            var strokeWidth = Math.Clamp((Number(line, "w") ?? Number(themeLine, "w") ?? 12_700) / EmuPerPoint,
                0, MaxStrokeWidth);
            var lineDash = line?.Elements().FirstOrDefault(IsLineDash) ?? themeLine?.Elements().FirstOrDefault(IsLineDash);
            var dash = lineDash is not null && lineDash.Name == A + "prstDash" ? (string?)lineDash.Attribute("val") : null;
            var customDash = lineDash is not null && lineDash.Name == A + "custDash" ? lineDash
                .Elements(A + "ds").Take(32).SelectMany(stop => new[]
                {
                    Math.Clamp((Number(stop, "d") ?? 0) / 100_000d, 0, 100),
                    Math.Clamp((Number(stop, "sp") ?? 0) / 100_000d, 0, 100)
                }).ToArray() : null;
            var head = (string?)(line?.Element(A + "headEnd") ?? themeLine?.Element(A + "headEnd"))?.Attribute("type");
            var tail = (string?)(line?.Element(A + "tailEnd") ?? themeLine?.Element(A + "tailEnd"))?.Attribute("type");
            incomplete |= stroke is null && lineFill is not null && lineFill.Name != A + "noFill" ||
                shapeProperties.Any(element => element?.Element(A + "effectLst")?.HasElements == true ||
                    element?.Element(A + "effectDag") is not null);
            double? cornerRadius = project && geometry == "roundRect" &&
                EditableCornerRadiusPreset(slide, shape, out var adjustment) is not null
                ? Math.Clamp(adjustment, 0, MaxCornerAdjustment) / CornerAdjustmentPerPercent : null;
            return new(geometry, fillColor, stroke, strokeWidth, rotation, flipHorizontal, flipVertical,
                null, null, dash, customDash, head, tail, gradient, paths, cornerRadius);
        }

        private static double Fraction(XElement? element, string name) =>
            Math.Clamp((Number(element, name) ?? 0) / 100_000d, -1, 1);

        private XElement? ThemeStyle(Slide slide, XElement? reference, string list)
        {
            if (slide.Layout?.ThemePath is not { } theme || Number(reference, "idx") is not (> 0 and { } index) ||
                index == 1000)
                return null;
            if (list == "fillStyleLst" && index > 1000)
            {
                list = "bgFillStyleLst";
                index -= 1000;
            }
            return ReadTheme(theme).Styles?
                .Element(A + list)?.Elements().ElementAtOrDefault(index - 1);
        }

        private string? DrawingColor(Slide slide, XElement? fill, XElement? reference)
        {
            if (fill?.Name != A + "solidFill")
                return null;
            return DrawingColorValue(slide, fill.Elements().FirstOrDefault(), reference);
        }

        private string? DrawingColorValue(Slide slide, XElement? color, XElement? reference)
        {
            var placeholder = (string?)color?.Attribute("val") == "phClr" ? reference?.Elements().FirstOrDefault() : color;
            return ResolveDrawingColor(slide, placeholder, color);
        }

        private int? ReadImage(Slide slide, XElement? blip)
        {
            if (EmbeddedImagePart(slide, (string?)blip?.Attribute(R + "embed")) is not { } image)
                return null;
            if (_imageIndexes.TryGetValue(image, out var index))
                return index;

            var path = PartPath(image);
            var length = _zip.PartLength(path);
            var contentType = image.ContentType;
            if (IsPreviewImage(contentType) && length > 0 && length <= _remainingImageBytes)
            {
                _remainingImageBytes -= length;
                if (_zip.TryGetValidatedEntry(path) is { } validated && validated.UncompressedBytes == length)
                {
                    if (validated.Image is { } info && info.Format == contentType)
                        _editablePictureImages.Add(image);
                    index = _images.Count;
                    _images.Add(_zip.ImageReference(contentType, validated));
                }
                else
                {
                    _budget.Charge(length + 512);
                    using var stream = image.GetStream(FileMode.Open, FileAccess.Read);
                    var bytes = new byte[(int)length];
                    stream.ReadExactly(bytes);
                    if (contentType == "image/png" && OfficeImageMetadata.ReadPngSize(bytes) is not null ||
                        contentType == "image/jpeg" && OfficeImageMetadata.ReadJpegSize(bytes) is not null)
                        _editablePictureImages.Add(image);
                    index = _images.Count;
                    _images.Add(new BrowserImage(bytes, contentType));
                }
            }
            _imageIndexes.Add(image, index);
            return index;
        }

        private static ImagePart? EmbeddedImagePart(Slide slide, string? id) =>
            id is { Length: > 0 } && slide.Part is { } source && source.TryGetPartById(id, out var part)
                ? part as ImagePart : null;
    }
}
