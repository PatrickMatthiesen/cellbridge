using System.Text;
using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private sealed record Bounds(double X, double Y, double Width, double Height);

    private sealed partial class Deck
    {
        private sealed record PlaceholderIndex(Dictionary<uint, XElement> ByIndex, Dictionary<string, XElement> ByType);
        private sealed record ShapeFormatting(Bounds? Bounds, XElement? Transform, XElement? Layout, XElement? Master,
            XElement? MasterStyle, bool IsTitle, XElement? FontReference);
        private readonly Dictionary<string, PlaceholderIndex> _placeholders = new(StringComparer.OrdinalIgnoreCase);

        private BrowserShape? ReadShape(Slide slide, XElement shape, ParagraphFingerprint? fingerprint, GroupFrame? parent,
            ref int remainingText, ref int remainingParagraphs,
            out bool incomplete)
        {
            incomplete = true;
            var id = Id(ShapeProperties(shape));
            if (id is 0 or > int.MaxValue || slide.AmbiguousIds.Contains(id))
                return null;
            if (shape.Name == P + "graphicFrame")
                return ReadTableShape(slide, shape, (int)id, fingerprint is not null, parent,
                    ref remainingText, ref remainingParagraphs, out incomplete);
            if (shape.Name != P + "sp" && shape.Name != P + "pic" && shape.Name != P + "cxnSp")
                return null;
            var formatting = ShapeLayout(slide, shape, parent is not null);
            if (formatting.Bounds is not { } bounds)
                return null;
            var x = bounds.X;
            var y = bounds.Y;
            BrowserSlideMatrix? groupMatrix = null;
            if (parent is { } group)
            {
                if (ReadGroupedShapeTransform(formatting.Transform, bounds, group) is not { } world)
                    return null;
                (x, y) = (world.X, world.Y);
                groupMatrix = world.Matrix;
            }

            incomplete = false;
            var paragraphs = fingerprint is null ? null : new List<BrowserSlideParagraph>();
            BrowserSlideFormat? firstStyle = null;
            var body = shape.Name == P + "sp" ? shape.Element(P + "txBody") : null;
            if (body is not null && !HasTextContent(shape, body))
                body = null;
            var editableBody = paragraphs is not null && body is not null && parent?.Locked != true && CanEditBody(shape, body);
            foreach (var paragraph in body?.Elements(A + "p") ?? [])
            {
                var text = paragraphs is null ? null : new StringBuilder();
                remainingText -= ReadParagraphText(paragraph, text);
                if (--remainingParagraphs < 0 || remainingText < 0)
                    throw new InvalidDataException("The presentation exceeds the browser's text limit.");
                var (format, digest, mixedProperties, typeface) = ReadParagraphFormat(slide, paragraph, body!, formatting, fingerprint);
                if (paragraphs is null)
                    continue;
                var editable = editableBody && CanEditParagraph(paragraph);
                firstStyle ??= format;
                paragraphs.Add(new BrowserSlideParagraph(text!.ToString(), _locked || !editable, format,
                    mixedProperties is null ? null : true, digest, mixedProperties, typeface));
                incomplete |= !editable;
            }
            var drawing = ReadDrawing(slide, shape, formatting, fingerprint is not null, parent is not null,
                body is not null && paragraphs is not null, out var textInsets, ref incomplete);
            if (paragraphs is null)
                return null;
            if (firstStyle is null && drawing is null)
            {
                incomplete = true;
                return null;
            }

            return new BrowserShape((int)id, x, y, bounds.Width, bounds.Height, firstStyle?.FontSize ?? 24,
                firstStyle?.Bold ?? false, firstStyle?.Color, paragraphs.ToArray(),
                parent is null ? BrowserPlaceholderRole(shape) : null,
                drawing, body is null ? null : ReadTextBox(body, formatting, textInsets), groupMatrix, parent?.Path,
                GroupTransform: parent is null || bounds.Width <= 0 || bounds.Height <= 0 ||
                    !TryReadObjectLocks(shape, out var locks) ? null :
                    GroupObjectTransform(parent, locks, isTable: false));
        }

        private bool CanEditShape(Slide slide, XElement shape)
        {
            if (IsHidden(shape) || !TryReadGroupParent(slide, shape, out var parent) || parent?.Locked == true)
                return false;

            var formatting = ShapeLayout(slide, shape, parent is not null);
            return formatting.Bounds is { } bounds &&
                (parent is null || ReadGroupedShapeTransform(formatting.Transform, bounds, parent) is not null);
        }

        private bool IsHidden(XElement shape) => IsOn((string?)ShapeProperties(shape)?.Attribute("hidden"));

        private XElement? Placeholder(XElement shape) =>
            shape.Element(P + "nvSpPr")?.Element(P + "nvPr")?.Element(P + "ph");

        private ShapeFormatting ShapeLayout(Slide slide, XElement shape, bool grouped)
        {
            var placeholder = Placeholder(shape);
            var type = (string?)placeholder?.Attribute("type") ?? "obj";
            XElement? layoutShape = null;
            XElement? masterShape = null;
            XElement? masterStyle = null;
            if (placeholder is not null && slide.Layout is { } layout)
            {
                var layoutIndex = Placeholders(layout.Path, P + "sldLayout");
                var index = (uint?)placeholder.Attribute("idx") ?? 0;
                layoutShape = layoutIndex.ByIndex.GetValueOrDefault(index);
                if (layoutShape is null && placeholder.Attribute("idx") is null)
                    layoutShape = layoutIndex.ByType.GetValueOrDefault(PlaceholderType(type));
                var layoutType = (string?)Placeholder(layoutShape ?? shape)?.Attribute("type") ?? type;
                type = placeholder.Attribute("type") is null ? layoutType : type;
                if (layout.MasterPath is { } master)
                    masterShape = Placeholders(master, P + "sldMaster").ByType.GetValueOrDefault(PlaceholderType(layoutType));
            }
            if (slide.Layout?.MasterPath is { } masterPath)
            {
                var styles = Root(masterPath, P + "sldMaster").Element(P + "txStyles");
                masterStyle = styles?.Element(P + (placeholder is null ? "otherStyle" : PlaceholderType(type) switch
                {
                    "title" => "titleStyle",
                    "body" => "bodyStyle",
                    _ => "otherStyle"
                }));
            }

            var directTransform = grouped ? OnlyElement(OnlyElement(shape, P + "spPr"), A + "xfrm") : Transform(shape);
            var layoutTransform = Transform(layoutShape);
            var masterTransform = Transform(masterShape);
            var title = PlaceholderType(type) == "title";
            var isConnector = shape.Name == P + "cxnSp" ||
                (string?)shape.Element(P + "spPr")?.Element(A + "prstGeom")?.Attribute("prst") == "line";
            var bounds = ReadBounds(directTransform, isConnector);
            if (!grouped)
                bounds ??= ReadBounds(layoutTransform) ?? ReadBounds(masterTransform) ??
                    (placeholder is null ? null : PlaceholderBounds(title));
            var transform = grouped ? directTransform : directTransform ?? layoutTransform ?? masterTransform;
            return new ShapeFormatting(bounds, transform, layoutShape, masterShape,
                masterStyle, title, FontReference(shape) ?? FontReference(layoutShape) ?? FontReference(masterShape));
        }

        private PlaceholderIndex Placeholders(string path, XName root)
        {
            if (_placeholders.TryGetValue(path, out var index))
                return index;
            index = new PlaceholderIndex([], new Dictionary<string, XElement>(StringComparer.Ordinal));
            foreach (var shape in ShapeTree(Root(path, root)).Elements(P + "sp"))
            {
                if (Placeholder(shape) is not { } placeholder)
                    continue;
                index.ByIndex.TryAdd((uint?)placeholder.Attribute("idx") ?? 0, shape);
                index.ByType.TryAdd(PlaceholderType((string?)placeholder.Attribute("type") ?? "obj"), shape);
            }
            _placeholders.Add(path, index);
            return index;
        }

        private static string PlaceholderType(string type) => type switch
        {
            "title" or "ctrTitle" => "title",
            "body" or "obj" or "subTitle" or "chart" or "tbl" or "clipArt" or "dgm" or "media" or "pic" => "body",
            _ => type
        };

        private XElement? Transform(XElement? shape) => shape?.Element(P + "spPr")?.Element(A + "xfrm");

        private Bounds? ReadBounds(XElement? transform, bool isConnector = false)
        {
            var offset = OnlyElement(transform, A + "off");
            var extent = OnlyElement(transform, A + "ext");
            return Number(offset, "x") is { } x && Number(offset, "y") is { } y &&
                Number(extent, "cx") is >= 0 and { } width && Number(extent, "cy") is >= 0 and { } height &&
                (isConnector ? width > 0 || height > 0 : width > 0 && height > 0)
                ? new Bounds(x / EmuPerPoint, y / EmuPerPoint, width / EmuPerPoint, height / EmuPerPoint)
                : null;
        }

        private Bounds PlaceholderBounds(bool title) => title
            ? new Bounds(_width * 0.075, _height * 0.10, _width * 0.85, _height * 0.18)
            : new Bounds(_width * 0.075, _height * 0.31, _width * 0.85, _height * 0.55);

        private bool HasTextContent(XElement shape, XElement body) =>
            IsOn((string?)shape.Element(P + "nvSpPr")?.Element(P + "cNvSpPr")?.Attribute("txBox")) ||
            Placeholder(shape) is not null ||
            body.Elements(A + "p").Any(paragraph => paragraph.Elements().Any(element =>
                element.Name != A + "pPr" && element.Name != A + "endParaRPr"));

        private bool CanEditBody(XElement shape, XElement body)
        {
            var locks = shape.Element(P + "nvSpPr")?.Element(P + "cNvSpPr")?.Elements(A + "spLocks") ?? [];
            return HasTextContent(shape, body) && shape.Elements(P + "txBody").Count() == 1 &&
                !locks.Any(element => IsOn((string?)element.Attribute("noTextEdit")) || IsOn((string?)element.Attribute("noSelect"))) &&
                body.Elements().All(element => element.Name == A + "bodyPr" || element.Name == A + "lstStyle" || element.Name == A + "p");
        }

        private bool CanEditParagraph(XElement paragraph) =>
            paragraph.Elements().All(element => element.Name == A + "pPr" || element.Name == A + "endParaRPr" ||
                element.Name == A + "r" && element.Elements(A + "t").Count() == 1 &&
                element.Element(A + "t")!.Nodes().All(node => node is XText) &&
                element.Elements().All(child => child.Name == A + "rPr" || child.Name == A + "t")) &&
            !paragraph.Descendants().Any(element => element.Name == A + "hlinkClick" || element.Name == A + "hlinkMouseOver");

        private string ParagraphText(XElement paragraph)
        {
            var text = new StringBuilder();
            ReadParagraphText(paragraph, text);
            return text.ToString();
        }

        private int ReadParagraphText(XElement paragraph, StringBuilder? text,
            Action<XElement, int, int>? readRun = null)
        {
            var length = 0;
            foreach (var element in paragraph.Elements())
            {
                if (element.Name == A + "r" || element.Name == A + "fld")
                {
                    var value = element.Element(A + "t")?.Value;
                    if (value is { Length: > 0 })
                        readRun?.Invoke(element, length, value.Length);
                    length += value?.Length ?? 0;
                    text?.Append(value);
                }
                else if (element.Name == A + "br")
                {
                    length++;
                    text?.Append('\n');
                }
                if (length > MaxParagraphText)
                    throw new InvalidDataException("The presentation exceeds the browser's paragraph size limit.");
            }
            return length;
        }

        private bool ReplaceText(XElement paragraph, string text)
        {
            var before = ParagraphText(paragraph);
            if (before == text)
                return false;
            var runs = paragraph.Elements(A + "r").Select(run => run.Element(A + "t")!).ToArray();
            if (runs.Length == 0)
            {
                var end = paragraph.Element(A + "endParaRPr");
                var run = new XElement(A + "r", end is null ? null : new XElement(A + "rPr", end.Attributes(), end.Nodes()),
                    new XElement(A + "t", text));
                if (end is not null)
                    end.AddBeforeSelf(run);
                else
                    paragraph.Add(run);
                return true;
            }

            // Preserve run boundaries around unchanged text and use the affected runs for the replacement.
            int prefix = 0, suffix = 0;
            while (prefix < Math.Min(before.Length, text.Length) && before[prefix] == text[prefix])
                prefix++;
            if (prefix != 0 && char.IsHighSurrogate(before[prefix - 1]))
                prefix--;
            while (suffix < Math.Min(before.Length, text.Length) - prefix && before[^(suffix + 1)] == text[^(suffix + 1)])
                suffix++;
            if (suffix != 0 && char.IsLowSurrogate(before[^suffix]))
                suffix--;

            var oldEnd = before.Length - suffix;
            var newEnd = text.Length - suffix;
            int oldOffset = 0, newOffset = 0;
            for (var index = 0; index < runs.Length; index++)
            {
                var run = runs[index];
                var current = run.Value;
                oldOffset += current.Length;
                var boundary = index == runs.Length - 1 ? text.Length
                    : oldOffset >= oldEnd ? newEnd + oldOffset - oldEnd
                    : oldOffset <= prefix ? oldOffset
                    : Math.Min(oldOffset, newEnd);
                if (boundary > newOffset && boundary < text.Length && char.IsHighSurrogate(text[boundary - 1]))
                    boundary--;
                var replacement = text.AsSpan(newOffset, boundary - newOffset);
                if (!replacement.SequenceEqual(current))
                    run.Value = replacement.ToString();
                newOffset = boundary;
            }
            return true;
        }
    }
}
