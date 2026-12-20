using System.Globalization;
using System.Xml.Linq;

namespace CellBridge.Client.Word;

internal sealed record WordParagraphLayout(double? Before, double? After, double? Left, double? Right, double? FirstLine,
    string? Fill, WordParagraphBorder? Top, WordParagraphBorder? Bottom, WordParagraphBorder? LeftBorder,
    string? Font, double? Size, string? Color, bool Bold, bool Italic, double? LineHeight, bool BreakBefore,
    double? ExactLineHeight = null, double? DotLeader = null);

internal sealed record WordParagraphBorder(double Width, string Color, double Space);

internal static partial class WordEditingPackage
{
    private sealed partial class Document
    {
        private static readonly WordParagraphLayout EmptyParagraphLayout =
            new(null, null, null, null, null, null, null, null, null, null, null, null, false, false, null, false);

        private WordParagraphLayout? ReadParagraphLayout(XElement block)
        {
            if (block.Name != W("p"))
                return null;

            var paragraphProperties = new List<XElement>();
            var runProperties = new List<XElement>();
            var direct = block.Element(W("pPr"));
            if (direct is not null)
                paragraphProperties.Add(direct);

            // Paragraph styles use the same depth limit as the editing projection.
            var id = AttributeValue(direct?.Element(W("pStyle"))) ?? _defaultStyleId;
            foreach (var style in ReadStyleInheritance(id)?.Styles ?? [])
            {
                if ((string?)style.Attribute(W("type")) != "paragraph")
                    break;
                if (style.Element(W("pPr")) is { } pPr)
                    paragraphProperties.Add(pPr);
                if (style.Element(W("rPr")) is { } rPr)
                    runProperties.Add(rPr);
            }

            var defaults = _styles?.Root?.Element(W("docDefaults"));
            if (defaults?.Element(W("pPrDefault"))?.Element(W("pPr")) is { } defaultParagraph)
                paragraphProperties.Add(defaultParagraph);
            if (defaults?.Element(W("rPrDefault"))?.Element(W("rPr")) is { } defaultRun)
                runProperties.Add(defaultRun);

            var (lineHeight, exactLineHeight) = ReadInheritedLineHeight();
            var rtl = ReadToggle(FindProperty(paragraphProperties, "bidi"));
            var firstLine = FindAttribute("ind", "hangingChars", "firstLineChars", "hanging", "firstLine");
            var tab = FindProperty(paragraphProperties, "tabs")?.Elements(W("tab")).LastOrDefault();
            var dotLeader = AttributeValue(tab) == "right" && (string?)tab?.Attribute(W("leader")) == "dot"
                ? ReadNumber((string?)tab?.Attribute(W("pos"))) / 20d : null;
            var layout = new WordParagraphLayout(
                ReadParagraphSpacing("before", "beforeAutospacing", "beforeLines"),
                ReadParagraphSpacing("after", "afterAutospacing", "afterLines"),
                ReadIndent(rtl ? "end" : "start", "left", rtl ? "endChars" : "startChars", "leftChars"),
                ReadIndent(rtl ? "start" : "end", "right", rtl ? "startChars" : "endChars", "rightChars"),
                firstLine?.Name.LocalName switch
                {
                    "hanging" => -ReadNumber(firstLine.Value) / 20d,
                    "firstLine" => ReadNumber(firstLine.Value) / 20d,
                    _ => null
                },
                ReadParagraphFill(FindProperty(paragraphProperties, "shd")),
                ReadParagraphBorder(FindProperty(paragraphProperties, "top", "pBdr")),
                ReadParagraphBorder(FindProperty(paragraphProperties, "bottom", "pBdr")),
                ReadParagraphBorder(FindProperty(paragraphProperties, "left", "pBdr")),
                ReadInheritedFont(),
                ReadSize(FindProperty(runProperties, "sz")?.Parent),
                ReadColor(FindProperty(runProperties, "color")?.Parent),
                ReadToggle(FindProperty(runProperties, "b")),
                ReadToggle(FindProperty(runProperties, "i")),
                lineHeight,
                ReadToggle(FindProperty(paragraphProperties, "pageBreakBefore")),
                exactLineHeight, dotLeader);
            return layout == EmptyParagraphLayout ? null : layout;

            bool ReadToggle(XElement? property) => property is not null && IsOn(AttributeValue(property));

            XElement? FindProperty(List<XElement> candidates, string name, string? container = null)
            {
                foreach (var properties in candidates)
                {
                    var parent = container is null ? properties : properties.Element(W(container));
                    if (parent?.Element(W(name)) is { } property)
                        return property;
                }
                return null;
            }

            XAttribute? FindAttribute(string property, params string[] names)
            {
                foreach (var properties in paragraphProperties)
                {
                    if (properties.Element(W(property)) is not { } element)
                        continue;
                    foreach (var name in names)
                        if (element.Attribute(W(name)) is { } attribute)
                            return attribute;
                }
                return null;
            }

            double? ReadParagraphSpacing(string name, string auto, string lines)
            {
                if (FindAttribute("spacing", auto) is { } automatic && IsOn(automatic.Value) ||
                    ReadNumber(FindAttribute("spacing", lines)?.Value) is > 0)
                    return null;
                return ReadNumber(FindAttribute("spacing", name)?.Value) / 20d;
            }

            double? ReadIndent(string logical, string physical, string logicalChars, string physicalChars)
            {
                var attribute = FindAttribute("ind", logicalChars, physicalChars, logical, physical);
                return attribute is not null && (attribute.Name.LocalName == logical || attribute.Name.LocalName == physical) &&
                    int.TryParse(attribute.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var twips)
                    ? twips / 20d : null;
            }

            string? ReadInheritedFont()
            {
                foreach (var script in FontScripts)
                {
                    var name = W(script);
                    var theme = W(script == "cs" ? "cstheme" : script + "Theme");
                    foreach (var properties in runProperties)
                    {
                        var fonts = properties.Element(W("rFonts"));
                        if ((string?)fonts?.Attribute(name) is { } font && IsFontName(font))
                            return font;
                        if (fonts?.Attribute(theme) is not null)
                            break;
                    }
                }
                return null;
            }

            (double? Multiple, double? Exact) ReadInheritedLineHeight()
            {
                // Direct line spacing belongs to WordParagraphProjection and stays editable there.
                if (direct?.Element(W("spacing"))?.Attribute(W("line")) is not null ||
                    ReadNumber(FindAttribute("spacing", "line")?.Value) is not int size || size <= 0)
                    return default;
                return FindAttribute("spacing", "lineRule")?.Value switch
                {
                    null or "auto" => (size / LineSpacingUnitsPerLine, null),
                    "exact" => (null, size / 20d),
                    _ => default
                };
            }
        }

        private string? ReadParagraphFill(XElement? shading)
        {
            var color = AttributeValue(shading) switch
            {
                "nil" => null,
                "solid" => (string?)shading?.Attribute(W("color")),
                _ => (string?)shading?.Attribute(W("fill"))
            };
            return color is not null && IsRgb(color) ? "#" + color.ToLowerInvariant() : null;
        }

        private WordParagraphBorder? ReadParagraphBorder(XElement? border)
        {
            if (border is null || AttributeValue(border) is null or "nil" or "none")
                return null;
            var width = border.Attribute(W("sz"));
            var eighths = width is null ? 4 : ReadNumber(width.Value);
            if (eighths is not (>= 2 and <= 96))
                return null;

            var color = (string?)border.Attribute(W("color"));
            if (color is null or "auto")
                color = "000000";
            return IsRgb(color)
                ? new WordParagraphBorder(eighths.Value / 8d, "#" + color.ToLowerInvariant(),
                    ReadNumber((string?)border.Attribute(W("space"))) ?? 0)
                : null;
        }
    }
}
