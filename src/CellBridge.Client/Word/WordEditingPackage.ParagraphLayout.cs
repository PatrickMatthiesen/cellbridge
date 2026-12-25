using System.Globalization;
using System.Text.Json.Serialization;
using System.Xml.Linq;

namespace CellBridge.Client.Word;

internal sealed record WordParagraphLayout(double? Before, double? After, double? Left, double? Right, double? FirstLine,
    string? Fill, WordParagraphBorder? Top, WordParagraphBorder? Bottom, WordParagraphBorder? LeftBorder,
    string? Font, double? Size, string? Color, bool Bold, bool Italic, double? LineHeight, bool BreakBefore,
    double? ExactLineHeight = null, double? DotLeader = null, double? MinimumLineHeight = null,
    WordParagraphGeometry? Inherited = null, string? StyleId = null, bool? KeepNext = null, bool? KeepLines = null,
    bool CanApplyStyle = false, int? OutlineLevel = null);

internal sealed record WordParagraphBorder(double Width, string Color, double Space);
internal sealed record WordParagraphGeometry(double? Before, double? After, double? Left, double? Right, bool BreakBefore,
    double? LineHeight = null, double? ExactLineHeight = null, double? MinimumLineHeight = null);

[JsonNumberHandling(JsonNumberHandling.Strict)]
internal sealed record WordParagraphSettings(int? BeforeTwips = null, int? AfterTwips = null, int? LeftTwips = null,
    int? RightTwips = null, bool? PageBreakBefore = null);

[Flags]
internal enum WordParagraphSettingLocks { None = 0, Before = 1, After = 2, Left = 4, Right = 8, PageBreak = 16, Line = 32 }

internal static partial class WordEditingPackage
{
    private sealed partial class Document
    {
        private const int NativeBodyOutlineLevel = 9;
        private static readonly WordParagraphLayout EmptyParagraphLayout =
            new(null, null, null, null, null, null, null, null, null, null, null, null, false, false, null, false);

        private List<XElement> ParagraphPropertyChain(XElement? direct, List<XElement>? runProperties = null)
        {
            var paragraphProperties = new List<XElement>();
            if (direct is not null)
                paragraphProperties.Add(direct);

            // Paragraph styles use the same depth limit as the editing projection.
            var id = ParagraphStyleId(direct);
            foreach (var style in ReadStyleInheritance(id)?.Styles ?? [])
            {
                if ((string?)style.Attribute(W("type")) != "paragraph")
                    break;
                if (style.Element(W("pPr")) is { } pPr)
                    paragraphProperties.Add(pPr);
                if (style.Element(W("rPr")) is { } rPr)
                    runProperties?.Add(rPr);
            }

            var defaults = _styles?.Root?.Element(W("docDefaults"));
            if (defaults?.Element(W("pPrDefault"))?.Element(W("pPr")) is { } defaultParagraph)
                paragraphProperties.Add(defaultParagraph);
            if (defaults?.Element(W("rPrDefault"))?.Element(W("rPr")) is { } defaultRun)
                runProperties?.Add(defaultRun);
            return paragraphProperties;
        }

        private int? ReadOutlineLevel(XElement? direct, List<XElement>? chain = null)
        {
            chain ??= ParagraphPropertyChain(direct);
            foreach (var properties in chain)
            {
                if (properties.Element(W("outlineLvl")) is { } outline)
                {
                    var level = ReadNativeOutlineLevel(outline);
                    return !properties.Elements(W("outlineLvl")).Skip(1).Any() && level is < NativeBodyOutlineLevel ? level + 1 : null;
                }
            }

            var id = ParagraphStyleId(direct);
            foreach (var style in ReadStyleInheritance(id)?.Styles ?? [])
            {
                var level = NativeHeadingLevel((string?)style.Attribute(W("styleId"))) ??
                    NativeHeadingLevel(AttributeValue(style.Element(W("name"))));
                if (level is not null)
                    return level;
            }
            return NativeHeadingLevel(id);
        }

        private int? ReadNativeOutlineLevel(XElement outline) =>
            IsSimpleValue(outline) && ReadNumber(AttributeValue(outline)) is int level && level is >= 0 and <= NativeBodyOutlineLevel
                ? level : null;

        private static int? NativeHeadingLevel(string? name)
        {
            if (name is null || name.Length is not (8 or 9) || !name.StartsWith("heading", StringComparison.OrdinalIgnoreCase) ||
                name.Length == 9 && name[7] != ' ' || name[^1] is < '1' or > '9')
                return null;
            return name[^1] - '0';
        }

        private (WordParagraphSettings? Settings, WordParagraphSettingLocks Locks) ReadParagraphSettings(XElement? direct)
        {
            var chain = ParagraphPropertyChain(direct);
            var locks = WordParagraphSettingLocks.None;
            var rtl = ReadParagraphToggle(FindParagraphProperty(chain, "bidi"));
            var before = ReadSpacingSide("before", WordParagraphSettingLocks.Before);
            var after = ReadSpacingSide("after", WordParagraphSettingLocks.After);
            var left = ReadIndentSide(rtl ? "end" : "start", "left", WordParagraphSettingLocks.Left);
            var right = ReadIndentSide(rtl ? "start" : "end", "right", WordParagraphSettingLocks.Right);
            bool? breakBefore = null;
            if (direct?.Element(W("pageBreakBefore")) is { } pageBreak)
            {
                if (!pageBreak.Nodes().Any() && IsToggleProperty(pageBreak))
                    breakBefore = IsOn(AttributeValue(pageBreak));
                else
                    locks |= WordParagraphSettingLocks.PageBreak;
            }
            if (direct?.Element(W("spacing")) is { } spacing &&
                (spacing.Attribute(W("line")) is not null || spacing.Attribute(W("lineRule")) is not null) &&
                ReadLineSpacing(direct) == default)
                locks |= WordParagraphSettingLocks.Line;
            var settings = new WordParagraphSettings(before, after, left, right, breakBefore);
            return (settings == new WordParagraphSettings() ? null : settings, locks);

            int? ReadSpacingSide(string name, WordParagraphSettingLocks flag)
            {
                var (auto, lines) = SpacingAlternatives(name);
                var twips = direct?.Element(W("spacing"))?.Attribute(W(name));
                var automatic = FindParagraphAttribute(chain, "spacing", auto);
                var lineUnits = FindParagraphAttribute(chain, "spacing", lines);
                if (automatic is not null && !IsOff(automatic.Value) ||
                    lineUnits is not null && ReadNumber(lineUnits.Value) != 0 ||
                    twips is not null && ReadNumber(twips.Value) is not >= 0)
                {
                    locks |= flag;
                    return null;
                }
                return ReadNumber(twips?.Value);
            }

            int? ReadIndentSide(string logical, string physical, WordParagraphSettingLocks flag)
            {
                var ind = direct?.Element(W("ind"));
                var logicalIndent = ind?.Attribute(W(logical));
                var physicalIndent = ind?.Attribute(W(physical));
                var twips = logicalIndent ?? physicalIndent;
                var effective = FindParagraphAttribute(chain, "ind", logical + "Chars", physical + "Chars", logical, physical);
                if (effective?.Name.LocalName == logical + "Chars" || effective?.Name.LocalName == physical + "Chars" ||
                    logicalIndent is not null && physicalIndent is not null ||
                    twips is not null && ReadSignedTwips(twips.Value) is null)
                {
                    locks |= flag;
                    return null;
                }
                return ReadSignedTwips(twips?.Value);
            }
        }

        private WordParagraphLayout? ReadParagraphLayout(XElement block, WordParagraphSettings? settings = null,
            bool projectLineFallback = false, bool canApplyStyle = false)
        {
            if (block.Name != W("p"))
                return null;

            var runProperties = new List<XElement>();
            var direct = block.Element(W("pPr"));
            var paragraphProperties = ParagraphPropertyChain(direct, runProperties);
            var directLine = direct?.Element(W("spacing"))?.Attribute(W("line")) is not null;
            var (lineHeight, exactLineHeight, minimumLineHeight) = directLine ? default : ReadLayoutLineHeight(paragraphProperties);
            var rtl = ReadParagraphToggle(FindParagraphProperty(paragraphProperties, "bidi"));
            var geometry = ReadGeometry(paragraphProperties, rtl);
            WordParagraphGeometry? inherited = null;
            if (direct is not null && (settings is not null || projectLineFallback))
            {
                // Keep direct switches such as bidi and the opposite spacing side when resolving inheritance.
                var fallback = new XElement(direct);
                if (settings is not null)
                    WriteParagraphSettings(fallback, settings, new(), rtl);
                paragraphProperties[0] = fallback;
                var (multiple, exact, minimum) = projectLineFallback
                    ? ReadLayoutLineHeight(paragraphProperties.Skip(1)) : (lineHeight, exactLineHeight, minimumLineHeight);
                inherited = ReadGeometry(paragraphProperties, rtl) with
                {
                    LineHeight = multiple, ExactLineHeight = exact, MinimumLineHeight = minimum
                };
                paragraphProperties[0] = direct;
            }
            var firstLine = FindAttribute("ind", "hangingChars", "firstLineChars", "hanging", "firstLine");
            var tab = FindParagraphProperty(paragraphProperties, "tabs")?.Elements(W("tab")).LastOrDefault();
            var dotLeader = AttributeValue(tab) == "right" && (string?)tab?.Attribute(W("leader")) == "dot"
                ? ReadNumber((string?)tab?.Attribute(W("pos"))) / 20d : null;
            var layout = new WordParagraphLayout(
                geometry.Before, geometry.After, geometry.Left, geometry.Right,
                firstLine?.Name.LocalName switch
                {
                    "hanging" => -ReadNumber(firstLine.Value) / 20d,
                    "firstLine" => ReadNumber(firstLine.Value) / 20d,
                    _ => null
                },
                ReadParagraphFill(FindParagraphProperty(paragraphProperties, "shd")),
                ReadParagraphBorder(FindParagraphProperty(paragraphProperties, "top", "pBdr")),
                ReadParagraphBorder(FindParagraphProperty(paragraphProperties, "bottom", "pBdr")),
                ReadParagraphBorder(FindParagraphProperty(paragraphProperties, "left", "pBdr")),
                ReadInheritedFont(),
                ReadSize(FindParagraphProperty(runProperties, "sz")?.Parent),
                ReadColor(FindParagraphProperty(runProperties, "color")?.Parent),
                ReadParagraphToggle(FindParagraphProperty(runProperties, "b")),
                ReadParagraphToggle(FindParagraphProperty(runProperties, "i")),
                lineHeight,
                geometry.BreakBefore,
                exactLineHeight, dotLeader, minimumLineHeight, inherited, ParagraphStyleId(direct),
                ReadOptionalParagraphToggle(FindParagraphProperty(paragraphProperties, "keepNext")),
                ReadOptionalParagraphToggle(FindParagraphProperty(paragraphProperties, "keepLines")), canApplyStyle,
                ReadOutlineLevel(direct, paragraphProperties));
            return layout == EmptyParagraphLayout ? null : layout;

            XAttribute? FindAttribute(string property, params string[] names) =>
                FindParagraphAttribute(paragraphProperties, property, names);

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
        }

        private (double? Multiple, double? Exact, double? Minimum) ReadLayoutLineHeight(IEnumerable<XElement> chain)
        {
            if (ReadNumber(FindParagraphAttribute(chain, "spacing", "line")?.Value) is not int size || size <= 0)
                return default;
            return FindParagraphAttribute(chain, "spacing", "lineRule")?.Value switch
            {
                null or "auto" => (size / LineSpacingUnitsPerLine, null, null),
                "exact" => (null, size / 20d, null),
                "atLeast" => (null, null, size / 20d),
                _ => default
            };
        }

        private static (string Automatic, string Lines) SpacingAlternatives(string name) =>
            (name + "Autospacing", name + "Lines");

        private static int? ReadSignedTwips(string? value) =>
            int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var twips) ? twips : null;

        private bool ReadParagraphToggle(XElement? property) => property is not null && IsOn(AttributeValue(property));

        private bool? ReadOptionalParagraphToggle(XElement? property) =>
            property is not null && !property.Nodes().Any() && IsToggleProperty(property) ? ReadParagraphToggle(property) : null;

        private XElement? FindParagraphProperty(List<XElement> candidates, string name, string? container = null)
        {
            foreach (var properties in candidates)
            {
                var parent = container is null ? properties : properties.Element(W(container));
                if (parent?.Element(W(name)) is { } property)
                    return property;
            }
            return null;
        }

        private XAttribute? FindParagraphAttribute(IEnumerable<XElement> candidates, string property, params string[] names)
        {
            foreach (var properties in candidates)
            {
                if (properties.Element(W(property)) is not { } element)
                    continue;
                foreach (var name in names)
                    if (element.Attribute(W(name)) is { } attribute)
                        return attribute;
            }
            return null;
        }

        private WordParagraphGeometry ReadGeometry(List<XElement> chain, bool rtl)
        {
            return new(Spacing("before"), Spacing("after"), Indent(rtl ? "end" : "start", "left"),
                Indent(rtl ? "start" : "end", "right"), ReadParagraphToggle(FindParagraphProperty(chain, "pageBreakBefore")));

            double? Spacing(string name)
            {
                var (auto, lines) = SpacingAlternatives(name);
                if (FindParagraphAttribute(chain, "spacing", auto) is { } automatic && IsOn(automatic.Value) ||
                    ReadNumber(FindParagraphAttribute(chain, "spacing", lines)?.Value) is > 0)
                    return null;
                return ReadNumber(FindParagraphAttribute(chain, "spacing", name)?.Value) / 20d;
            }

            double? Indent(string logical, string physical)
            {
                var attribute = FindParagraphAttribute(chain, "ind", logical + "Chars", physical + "Chars", logical, physical);
                return attribute is not null && (attribute.Name.LocalName == logical || attribute.Name.LocalName == physical)
                    ? ReadSignedTwips(attribute.Value) / 20d : null;
            }
        }

        private bool EditParagraphSettings(XElement element, XElement? properties, WordParagraphSettings settings)
        {
            var (original, locks) = ReadParagraphSettings(properties);
            original ??= new();
            if (settings == original)
                return false;
            if (locks.HasFlag(WordParagraphSettingLocks.Before) && settings.BeforeTwips != original.BeforeTwips ||
                locks.HasFlag(WordParagraphSettingLocks.After) && settings.AfterTwips != original.AfterTwips ||
                locks.HasFlag(WordParagraphSettingLocks.Left) && settings.LeftTwips != original.LeftTwips ||
                locks.HasFlag(WordParagraphSettingLocks.Right) && settings.RightTwips != original.RightTwips ||
                locks.HasFlag(WordParagraphSettingLocks.PageBreak) && settings.PageBreakBefore != original.PageBreakBefore)
                throw new InvalidDataException("Keep the unsupported imported paragraph settings unchanged.");
            var rtl = ReadParagraphToggle(FindParagraphProperty(ParagraphPropertyChain(properties), "bidi"));
            WriteParagraphSettings(properties ?? AddParagraphProperties(element), original, settings, rtl);
            return true;
        }

        private void WriteParagraphSettings(XElement properties, WordParagraphSettings before, WordParagraphSettings after, bool rtl)
        {
            WriteMeasure("spacing", "before", before.BeforeTwips, after.BeforeTwips);
            WriteMeasure("spacing", "after", before.AfterTwips, after.AfterTwips);
            WriteIndent(rtl ? "end" : "start", "left", before.LeftTwips, after.LeftTwips);
            WriteIndent(rtl ? "start" : "end", "right", before.RightTwips, after.RightTwips);
            if (before.PageBreakBefore != after.PageBreakBefore)
            {
                if (after.PageBreakBefore is not bool enabled)
                    properties.Element(W("pageBreakBefore"))?.Remove();
                else
                    GetOrAddLayoutProperty(properties, "pageBreakBefore").SetAttributeValue(W("val"), enabled ? null : "0");
            }

            void WriteIndent(string logical, string physical, int? oldValue, int? newValue)
            {
                var ind = properties.Element(W("ind"));
                var name = ind?.Attribute(W(logical)) is not null ||
                    ind?.Attribute(W(physical)) is null && _word.NamespaceName == Strict ? logical : physical;
                WriteMeasure("ind", name, oldValue, newValue);
            }

            void WriteMeasure(string property, string name, int? oldValue, int? newValue)
            {
                if (oldValue == newValue)
                    return;
                var container = newValue.HasValue ? GetOrAddLayoutProperty(properties, property) : properties.Element(W(property));
                if (container is null)
                    return;
                container.SetAttributeValue(W(name), newValue?.ToString(CultureInfo.InvariantCulture));
                RemoveEmptyLayoutProperty(container);
            }
        }

        private static void RemoveEmptyLayoutProperty(XElement property)
        {
            if (!property.Nodes().Any() && property.Attributes().All(attribute => attribute.IsNamespaceDeclaration))
                property.Remove();
        }

        private XElement GetOrAddLayoutProperty(XElement properties, string name)
        {
            if (properties.Element(W(name)) is { } existing)
                return existing;
            var property = new XElement(W(name));
            var rank = Array.IndexOf(ParagraphPropertyOrder, name);
            var later = properties.Elements().FirstOrDefault(element => element.Name.Namespace == _word &&
                Array.IndexOf(ParagraphPropertyOrder, element.Name.LocalName) > rank);
            if (later is null)
                properties.Add(property);
            else
                later.AddBeforeSelf(property);
            return property;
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
