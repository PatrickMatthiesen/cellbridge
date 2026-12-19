using System.Text.Json.Serialization;
using System.Xml.Linq;
using CellBridge.Client;
using DocumentFormat.OpenXml.Packaging;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserSlideDrawing(string? Geometry, string? Fill, string? Stroke, double StrokeWidth,
    double Rotation, bool FlipHorizontal, bool FlipVertical, int? Image, BrowserSlideCrop? Crop,
    string? Dash, double[]? CustomDash, string? Head, string? Tail,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlideGradient? Gradient = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserSlidePath[]? Paths = null);
internal sealed record BrowserSlideCrop(double Left, double Top, double Right, double Bottom);
internal sealed record BrowserSlideTextBox(double Left, double Top, double Right, double Bottom, string? Anchor);

internal static partial class BrowserSlides
{
    private sealed partial class Deck
    {
        private const long MaxProjectedImages = 8 * 1024 * 1024;
        private readonly Dictionary<ImagePart, int?> _imageIndexes = [];
        private readonly List<string> _images = [];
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
            bool includeImages, bool grouped, bool includeTextInsets, out TextInsets textInsets, ref bool incomplete)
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
                var image = includeImages ? ReadImage(slide, picture?.Element(A + "blip")) : null;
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
                return image is null ? null : new(null, null, null, 0, rotation, flipHorizontal, flipVertical,
                    image, crop, null, null, null, null);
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
            var strokeWidth = Math.Clamp((Number(line, "w") ?? Number(themeLine, "w") ?? 12_700) / EmuPerPoint, 0, 1584);
            var dash = (string?)(line?.Element(A + "prstDash") ?? themeLine?.Element(A + "prstDash"))?.Attribute("val");
            var customDash = (line?.Element(A + "custDash") ?? themeLine?.Element(A + "custDash"))?
                .Elements(A + "ds").Take(32).SelectMany(stop => new[]
                {
                    Math.Clamp((Number(stop, "d") ?? 0) / 100_000d, 0, 100),
                    Math.Clamp((Number(stop, "sp") ?? 0) / 100_000d, 0, 100)
                }).ToArray();
            var head = (string?)line?.Element(A + "headEnd")?.Attribute("type");
            var tail = (string?)line?.Element(A + "tailEnd")?.Attribute("type");
            incomplete |= stroke is null && lineFill is not null && lineFill.Name != A + "noFill" ||
                shapeProperties.Any(element => element?.Element(A + "effectLst")?.HasElements == true ||
                    element?.Element(A + "effectDag") is not null);
            return new(geometry, fillColor, stroke, strokeWidth, rotation, flipHorizontal, flipVertical,
                null, null, dash, customDash, head, tail, gradient, paths);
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
            if (slide.Part is null || (string?)blip?.Attribute(R + "embed") is not { } id ||
                !slide.Part.TryGetPartById(id, out var part) || part is not ImagePart image)
                return null;
            if (_imageIndexes.TryGetValue(image, out var index))
                return index;

            var length = _zip.PartLength(PartPath(image));
            var contentType = image.ContentType;
            if (contentType is "image/png" or "image/jpeg" or "image/gif" or "image/webp" or "image/bmp" &&
                length > 0 && length <= _remainingImageBytes)
            {
                _remainingImageBytes -= length;
                _budget.Charge(length * 4);
                using var stream = image.GetStream(FileMode.Open, FileAccess.Read);
                var bytes = new byte[(int)length];
                stream.ReadExactly(bytes);
                index = _images.Count;
                _images.Add(BrowserImage.ToDataUrl(bytes, contentType));
            }
            _imageIndexes.Add(image, index);
            return index;
        }
    }
}
