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
            XElement? MasterStyle, bool IsTitle);
        private readonly Dictionary<string, PlaceholderIndex> _placeholders = new(StringComparer.OrdinalIgnoreCase);

        private bool TryReadShape(Slide slide, XElement shape, ref int remainingText, ref int remainingParagraphs,
            out BrowserShape result, out bool incomplete)
        {
            result = null!;
            incomplete = false;
            var id = Id(ShapeProperties(shape));
            if (id is 0 or > int.MaxValue || slide.AmbiguousIds.Contains(id) || IsHidden(shape) ||
                shape.Element(P + "txBody") is not { } body)
                return false;
            var formatting = ShapeLayout(slide, shape);
            if (formatting.Bounds is not { } bounds)
                return false;

            var paragraphs = new List<BrowserSlideParagraph>();
            var editableBody = CanEditBody(shape, body);
            foreach (var paragraph in body.Elements(A + "p"))
            {
                var text = ParagraphText(paragraph);
                remainingText -= text.Length;
                if (--remainingParagraphs < 0 || remainingText < 0 || text.Length > MaxParagraphText)
                    throw new InvalidDataException("The presentation exceeds the browser's text limit.");
                var editable = editableBody && CanEditParagraph(paragraph);
                paragraphs.Add(new BrowserSlideParagraph(text, _locked || !editable));
                incomplete |= !editable;
            }
            if (paragraphs.Count == 0)
                return false;

            var style = TextStyle(body.Element(A + "p")!, body, formatting);
            incomplete |= Number(formatting.Transform, "rot") is not (null or 0) ||
                IsOn((string?)formatting.Transform?.Attribute("flipH")) || IsOn((string?)formatting.Transform?.Attribute("flipV")) ||
                shape.Element(P + "spPr")?.Elements().Any(element => element.Name == A + "custGeom" ||
                    element.Name == A + "prstGeom" && (string?)element.Attribute("prst") != "rect" ||
                    element.Name == A + "gradFill" || element.Name == A + "blipFill") == true;
            result = new BrowserShape((int)id, bounds.X, bounds.Y, bounds.Width, bounds.Height, style.Size, style.Bold,
                style.Color, paragraphs.ToArray(), BrowserPlaceholderRole(shape));
            return true;
        }

        private bool IsHidden(XElement shape) => IsOn((string?)ShapeProperties(shape)?.Attribute("hidden"));

        private XElement? Placeholder(XElement shape) =>
            shape.Element(P + "nvSpPr")?.Element(P + "nvPr")?.Element(P + "ph");

        private ShapeFormatting ShapeLayout(Slide slide, XElement shape)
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
                {
                    masterShape = Placeholders(master, P + "sldMaster").ByType.GetValueOrDefault(PlaceholderType(layoutType));
                    var styles = Root(master, P + "sldMaster").Element(P + "txStyles");
                    masterStyle = styles?.Element(P + (PlaceholderType(type) switch
                    {
                        "title" => "titleStyle",
                        "body" => "bodyStyle",
                        _ => "otherStyle"
                    }));
                }
            }

            var directTransform = Transform(shape);
            var layoutTransform = Transform(layoutShape);
            var masterTransform = Transform(masterShape);
            var title = PlaceholderType(type) == "title";
            var bounds = ReadBounds(directTransform) ?? ReadBounds(layoutTransform) ?? ReadBounds(masterTransform) ??
                (placeholder is null ? null : PlaceholderBounds(title));
            return new ShapeFormatting(bounds, directTransform ?? layoutTransform ?? masterTransform, layoutShape, masterShape,
                masterStyle, title);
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

        private Bounds? ReadBounds(XElement? transform)
        {
            var offset = transform?.Element(A + "off");
            var extent = transform?.Element(A + "ext");
            return Number(offset, "x") is { } x && Number(offset, "y") is { } y &&
                Number(extent, "cx") is > 0 and { } width && Number(extent, "cy") is > 0 and { } height
                ? new Bounds(x / EmuPerPoint, y / EmuPerPoint, width / EmuPerPoint, height / EmuPerPoint)
                : null;
        }

        private Bounds PlaceholderBounds(bool title) => title
            ? new Bounds(_width * 0.075, _height * 0.10, _width * 0.85, _height * 0.18)
            : new Bounds(_width * 0.075, _height * 0.31, _width * 0.85, _height * 0.55);

        private (double Size, bool Bold, string? Color) TextStyle(XElement paragraph, XElement body,
            ShapeFormatting formatting)
        {
            var paragraphProperties = paragraph.Element(A + "pPr");
            var level = Math.Clamp(Number(paragraphProperties, "lvl") ?? 0, 0, 8);
            var levelName = A + $"lvl{level + 1}pPr";
            var run = paragraph.Elements().FirstOrDefault(element =>
                (element.Name == A + "r" || element.Name == A + "fld") && element.Element(A + "t")?.Value.Length > 0);
            XElement?[] candidates =
            [
                run?.Element(A + "rPr"),
                run is null ? paragraph.Element(A + "endParaRPr") : null,
                paragraphProperties?.Element(A + "defRPr"),
                ListStyle(body.Element(A + "lstStyle"), levelName),
                PlaceholderStyle(formatting.Layout, levelName),
                PlaceholderStyle(formatting.Master, levelName),
                ListStyle(formatting.MasterStyle, levelName),
                ListStyle(_presentation.Element(P + "defaultTextStyle"), levelName)
            ];
            var size = candidates.Select(candidate => Number(candidate, "sz")).FirstOrDefault(value => value is >= 100 and <= 400_000);
            var bold = candidates.Select(candidate => (string?)candidate?.Attribute("b")).FirstOrDefault(value => value is not null);
            var fill = candidates.Select(candidate => candidate?.Elements().FirstOrDefault(element =>
                element.Name.Namespace == A && element.Name.LocalName is
                    "solidFill" or "noFill" or "gradFill" or "blipFill" or "pattFill" or "grpFill"))
                .FirstOrDefault(element => element is not null);
            var rgb = (string?)fill?.Element(A + "srgbClr")?.Attribute("val");
            return (size / 100d ?? (formatting.IsTitle ? 36 : 24), IsOn(bold),
                rgb?.Length == 6 && rgb.All(Uri.IsHexDigit) ? "#" + rgb.ToLowerInvariant() : null);
        }

        private XElement? PlaceholderStyle(XElement? shape, XName level)
        {
            var body = shape?.Element(P + "txBody");
            return ListStyle(body?.Element(A + "lstStyle"), level) ??
                body?.Element(A + "p")?.Element(A + "pPr")?.Element(A + "defRPr");
        }

        private XElement? ListStyle(XElement? style, XName level) =>
            style?.Element(level)?.Element(A + "defRPr") ?? style?.Element(A + "defPPr")?.Element(A + "defRPr");

        private bool CanEditBody(XElement shape, XElement body) =>
            shape.Elements(P + "txBody").Count() == 1 &&
            !IsOn((string?)shape.Element(P + "nvSpPr")?.Element(P + "cNvSpPr")?.Element(A + "spLocks")?.Attribute("noTextEdit")) &&
            body.Elements().All(element => element.Name == A + "bodyPr" || element.Name == A + "lstStyle" || element.Name == A + "p");

        private bool CanEditParagraph(XElement paragraph) =>
            paragraph.Elements().All(element => element.Name == A + "pPr" || element.Name == A + "endParaRPr" ||
                element.Name == A + "r" && element.Elements(A + "t").Count() == 1 &&
                element.Element(A + "t")!.Nodes().All(node => node is XText) &&
                element.Elements().All(child => child.Name == A + "rPr" || child.Name == A + "t")) &&
            !paragraph.Descendants().Any(element => element.Name == A + "hlinkClick" || element.Name == A + "hlinkMouseOver");

        private string ParagraphText(XElement paragraph)
        {
            var text = new StringBuilder();
            foreach (var element in paragraph.Elements())
            {
                if (element.Name == A + "r" || element.Name == A + "fld")
                    text.Append(element.Element(A + "t")?.Value);
                else if (element.Name == A + "br")
                    text.Append('\n');
                if (text.Length > MaxParagraphText)
                    throw new InvalidDataException("The presentation exceeds the browser's paragraph size limit.");
            }
            return text.ToString();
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
