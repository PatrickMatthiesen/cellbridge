using System.Globalization;
using System.Xml;
using System.Xml.Linq;

namespace CellBridge.Client.Word;

internal static partial class WordEditingPackage
{
    private const double LineSpacingUnitsPerLine = 240;
    private static readonly string[] RunPropertyOrder =
    [
        "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow",
        "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern",
        "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs",
        "em", "lang", "eastAsianLayout", "specVanish", "oMath"
    ];
    private static readonly string[] FontScripts = ["ascii", "hAnsi", "eastAsia", "cs"];

    private static void ValidateRunFormatting(WordRunProjection run)
    {
        if (run.Font is { } font && (!IsFontName(font) || !IsXmlText(font)) ||
            run.Size is double size && !IsFontSize(size) ||
            run.Color is { } color && (color.Length != 7 || color[0] != '#' || !IsRgb(color.AsSpan(1))))
            throw new InvalidDataException("Choose a valid font name, point size, and RGB color.");
        if (run.Highlight is { } highlight && highlight != "inherit" && !IsHighlight(highlight))
            throw new InvalidDataException("Choose a supported Word highlight color or clear direct highlighting.");
        if (run.Link is { } link && !IsExternalHyperlink(link))
            throw new InvalidDataException("Choose an absolute HTTP or HTTPS hyperlink.");
        if (run.VerticalAlign is not (null or "subscript" or "superscript"))
            throw new InvalidDataException("Choose subscript, superscript, or clear vertical alignment.");
    }

    private static bool IsFontName(string font) => font.Length <= 255 && !string.IsNullOrWhiteSpace(font);
    private static bool IsFontSize(double size) => size is >= 0.5 and <= 1638;
    private static bool IsHighlight(string? highlight) => highlight is
        "black" or "blue" or "cyan" or "green" or "magenta" or "red" or "yellow" or "white" or
        "darkBlue" or "darkCyan" or "darkGreen" or "darkMagenta" or "darkRed" or "darkYellow" or "darkGray" or "lightGray" or "none";

    private static double ToLineSpacingUnits(double multiple) =>
        Math.Round(multiple * LineSpacingUnitsPerLine, MidpointRounding.AwayFromZero);

    private static void ValidateLineSpacing(WordParagraphProjection paragraph)
    {
        var valid = paragraph.LineRule switch
        {
            null => paragraph.LineTwips is null && (paragraph.LineSpacing is not double multiple ||
                ToLineSpacingUnits(multiple) is >= 1 and <= int.MaxValue),
            "inherit" => paragraph.LineSpacing is null && paragraph.LineTwips is null,
            "exact" or "atLeast" => paragraph.LineSpacing is null && paragraph.LineTwips is > 0,
            _ => false
        };
        if (!valid)
            throw new InvalidDataException("Choose inherited line spacing, a positive multiple, or a positive exact or minimum spacing in twips.");
    }

    private static bool IsRgb(ReadOnlySpan<char> value) =>
        value.Length == 6 && uint.TryParse(value, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out _);

    private static bool IsXmlText(string value)
    {
        try
        {
            XmlConvert.VerifyXmlChars(value);
            return true;
        }
        catch (XmlException)
        {
            return false;
        }
    }

    private sealed partial class Document
    {
        private bool TryReadParagraphMarkers(XElement paragraph, bool allowExternalHyperlinks = false, BookmarkRange? bookmark = null)
        {
            string? goBack = null;
            var closedGoBack = false;
            foreach (var child in paragraph.Elements())
            {
                if (child == bookmark?.Start || child == bookmark?.End || child.Name == W("pPr") || child.Name == W("r") ||
                    allowExternalHyperlinks && child.Name == W("hyperlink") && IsEditableExternalHyperlink(child))
                    continue;
                if (child.Nodes().Any())
                    return false;
                if (child.Name == W("proofErr") && child.Attributes().All(attribute => attribute.Name == W("type")) &&
                    (string?)child.Attribute(W("type")) is "spellStart" or "spellEnd" or "gramStart" or "gramEnd")
                    continue;
                var id = (string?)child.Attribute(W("id"));
                if (bookmark is null && goBack is null && id is { Length: > 0 } && child.Name == W("bookmarkStart") &&
                    (string?)child.Attribute(W("name")) == "_GoBack" &&
                    child.Attributes().All(attribute => attribute.Name == W("id") || attribute.Name == W("name")))
                {
                    goBack = id;
                    continue;
                }
                if (goBack is not null && id == goBack && !closedGoBack && child.Name == W("bookmarkEnd") &&
                    child.Attributes().All(attribute => attribute.Name == W("id")))
                {
                    closedGoBack = true;
                    continue;
                }
                return false;
            }
            return goBack is null || closedGoBack;
        }

        private bool IsRenderedPageBreak(XElement element) =>
            element.Name == W("lastRenderedPageBreak") && !element.HasAttributes && !element.Nodes().Any();

        private bool IsSupportedRunProperty(XElement property)
        {
            if (property.Name.Namespace != _word || property.Nodes().Any() ||
                property.Attributes().Any(attribute => attribute.Name.Namespace != _word))
                return false;
            return property.Name.LocalName switch
            {
                "oMath" => false,
                "rStyle" => IsSimpleValue(property),
                "b" or "bCs" or "i" or "iCs" or "strike" or "dstrike" => IsToggleProperty(property),
                "vanish" or "webHidden" or "specVanish" => IsOff(AttributeValue(property)),
                "u" => AttributeValue(property) is { Length: > 0 },
                "vertAlign" => IsSimpleValue(property) && AttributeValue(property) is "baseline" or "subscript" or "superscript",
                _ => Array.IndexOf(RunPropertyOrder, property.Name.LocalName) >= 0
            };
        }

        private bool IsToggleProperty(XElement property) =>
            property.Attributes().All(attribute => attribute.Name == W("val")) &&
            (IsOn(AttributeValue(property)) || IsOff(AttributeValue(property)));

        private string? ReadFont(XElement? properties)
        {
            var fonts = properties?.Element(W("rFonts"));
            foreach (var script in FontScripts)
                if ((string?)fonts?.Attribute(W(script)) is { } font && IsFontName(font))
                    return font;
            return null;
        }

        private double? ReadSize(XElement? properties) =>
            double.TryParse(AttributeValue(properties?.Element(W("sz"))), NumberStyles.None, CultureInfo.InvariantCulture,
                out var size) && IsFontSize(size / 2) ? size / 2 : null;

        private string? ReadColor(XElement? properties) =>
            AttributeValue(properties?.Element(W("color"))) is { } color && IsRgb(color) ? "#" + color.ToLowerInvariant() : null;

        private string? ReadHighlight(XElement? properties)
        {
            var value = AttributeValue(properties?.Element(W("highlight")));
            return IsHighlight(value) ? value : null;
        }

        private (double? Multiple, string? Rule, int? Twips) ReadLineSpacing(XElement? properties)
        {
            var spacing = properties?.Element(W("spacing"));
            if (!int.TryParse((string?)spacing?.Attribute(W("line")), NumberStyles.Integer, CultureInfo.InvariantCulture, out var line) ||
                line <= 0)
                return default;
            return (string?)spacing?.Attribute(W("lineRule")) switch
            {
                null or "auto" => (line / LineSpacingUnitsPerLine, null, null),
                "exact" => (null, "exact", line),
                "atLeast" => (null, "atLeast", line),
                _ => default
            };
        }

        private bool ClearLineSpacing(XElement? properties)
        {
            if (properties?.Element(W("spacing")) is not { } spacing)
                return false;
            var line = spacing.Attribute(W("line"));
            var rule = spacing.Attribute(W("lineRule"));
            line?.Remove();
            rule?.Remove();
            if (!spacing.HasElements && !HasOtherNodes(spacing) && spacing.Attributes().All(attribute => attribute.IsNamespaceDeclaration))
            {
                spacing.Remove();
                return true;
            }
            return line is not null || rule is not null;
        }

        private void WriteLineSpacing(XElement properties, int line, string rule)
        {
            var spacing = GetOrAddLayoutProperty(properties, "spacing");
            spacing.SetAttributeValue(W("line"), line.ToString(CultureInfo.InvariantCulture));
            spacing.SetAttributeValue(W("lineRule"), rule);
        }

        private bool EditRuns(XElement paragraph, WordRunProjection[] original, WordRunProjection[] after, BookmarkRange? bookmark = null)
        {
            var ignoreSource = after.All(run => run.SourceRun is null);
            if (MergeRuns(original, ignoreSource).SequenceEqual(MergeRuns(after, ignoreSource)))
                return false;

            if (paragraph.Attribute(WordPackage.ParagraphId) is not null &&
                !original.SelectMany(run => run.Text).SequenceEqual(after.SelectMany(run => run.Text)))
                WordPackage.MarkTextChanged(paragraph);

            var elements = ParagraphInlineElements(paragraph).ToArray();
            var sourceRuns = elements.Where(child => child.Name == W("r")).ToArray();
            var sourceLinks = Array.ConvertAll(sourceRuns, run => run.Parent == paragraph ? null : run.Parent);
            var boundaries = Enumerable.Repeat(after.Length, original.Length + 1).ToArray();
            var referenced = new bool[original.Length];
            for (var index = after.Length - 1; index >= 0; index--)
                if (after[index].SourceRun is int source)
                {
                    boundaries[source] = index;
                    referenced[source] = true;
                }
            for (var index = original.Length - 1; index > 0; index--)
                boundaries[index] = Math.Min(boundaries[index], boundaries[index + 1]);
            boundaries[0] = 0;

            // Keep paragraph markers and empty source runs between the surviving runs they belonged to.
            var markers = new List<(int Position, XElement Element, int? RunIndex)>();
            var boundary = 0;
            foreach (var element in elements)
            {
                if (element.Name == W("r"))
                {
                    if (original[boundary].Text.Length == 0 && !referenced[boundary])
                        markers.Add((boundaries[boundary], element, boundary));
                    boundary++;
                }
                else if (element != bookmark?.Start && element != bookmark?.End)
                {
                    markers.Add((boundaries[boundary], element, null));
                }
                element.Remove();
            }
            paragraph.Elements(W("hyperlink")).Remove();
            if (bookmark is not null)
                paragraph.Add(bookmark.Start);

            var marker = 0;
            var usedSources = new HashSet<int>();
            XElement? hyperlink = null;
            XElement? currentSourceLink = null;
            string? currentTarget = null;
            for (var index = 0; index <= after.Length; index++)
            {
                while (marker < markers.Count && markers[marker].Position == index)
                {
                    var item = markers[marker++];
                    AddRunElement(item.Element, item.RunIndex is int runIndex ? original[runIndex].Link : null, item.RunIndex);
                }
                if (index == after.Length)
                    break;
                var run = after[index];
                var element = run.SourceRun is int source
                    ? CreateRun(run, original[source], sourceRuns[source], usedSources.Add(source))
                    : CreateRun(run, null, null, keepPageBreaks: false);
                AddRunElement(element, run.Link, run.SourceRun);
            }
            if (bookmark is not null)
            {
                if (after.Length == 0 && !paragraph.Elements(W("r")).Any())
                {
                    var format = Array.FindIndex(original, run => run.Text.Length != 0);
                    if (format >= 0 && sourceRuns[format].Element(W("rPr")) is not null)
                        paragraph.Add(CreateRun(original[format] with { Text = "" }, original[format], sourceRuns[format], keepPageBreaks: false));
                }
                paragraph.Add(bookmark.End);
            }
            return true;

            void AddRunElement(XElement element, string? target, int? source)
            {
                if (target is null)
                {
                    hyperlink = null;
                    paragraph.Add(element);
                    return;
                }

                var sourceLink = source is int runIndex ? sourceLinks[runIndex] : null;
                if (hyperlink is null || currentTarget != target || currentSourceLink != sourceLink)
                {
                    var originalId = source is int index && original[index].Link == target
                        ? (string?)sourceLink?.Attribute(HyperlinkRelationshipId) : null;
                    hyperlink = CreateExternalHyperlink(target, sourceLink, originalId);
                    paragraph.Add(hyperlink);
                    currentTarget = target;
                    currentSourceLink = sourceLink;
                }
                hyperlink.Add(element);
            }
        }

        private XElement CreateRun(WordRunProjection run, WordRunProjection? original, XElement? source, bool keepPageBreaks)
        {
            if (source is not null && run == original && keepPageBreaks)
                return source;

            var result = source is null ? new XElement(W("r")) : new XElement(source);
            var properties = result.Element(W("rPr")) ?? new XElement(W("rPr"));
            if (run.Bold != (original?.Bold ?? false))
                SetRunProperty(properties, "b", Toggle("b", run.Bold, original is not null));
            if (run.Italic != (original?.Italic ?? false))
                SetRunProperty(properties, "i", Toggle("i", run.Italic, original is not null));
            if (run.Underline != (original?.Underline ?? false))
                SetRunProperty(properties, "u", ValueElement("u", run.Underline ? "single" : "none"));
            if (run.Strike != (original?.Strike ?? false))
            {
                SetRunProperty(properties, "strike", Toggle("strike", run.Strike, original is not null));
                SetRunProperty(properties, "dstrike", null);
            }
            if (run.Font != original?.Font)
                WriteFont(properties, run.Font);
            if (run.Size != original?.Size)
                SetRunProperty(properties, "sz", run.Size is double points
                    ? ValueElement("sz", Math.Round(points * 2, MidpointRounding.AwayFromZero).ToString(CultureInfo.InvariantCulture)) : null);
            if (run.Color != original?.Color)
                SetRunProperty(properties, "color", run.Color is { } color ? ValueElement("color", color[1..].ToUpperInvariant()) : null);
            if (run.Highlight is { } highlight && highlight != original?.Highlight)
                SetRunProperty(properties, "highlight", highlight == "inherit" ? null : ValueElement("highlight", highlight));
            if (run.VerticalAlign != original?.VerticalAlign)
                SetRunProperty(properties, "vertAlign", run.VerticalAlign is { } alignment ? ValueElement("vertAlign", alignment) : null);

            if (properties.Parent is null && properties.HasElements)
                result.AddFirst(properties);
            if (!keepPageBreaks)
                result.Elements(W("lastRenderedPageBreak")).Remove();
            if (run.Text != original?.Text)
                ReplaceRunText(result, properties, run.Text);
            return result;
        }

        private XElement? Toggle(string name, bool on, bool hasSource) =>
            on ? new XElement(W(name)) : hasSource ? ValueElement(name, "0") : null;

        private void WriteFont(XElement properties, string? font)
        {
            if (font is null)
            {
                // ReadFont can fall back to any script. Reset every direct font override together.
                properties.Element(W("rFonts"))?.Remove();
                return;
            }
            var previous = properties.Element(W("rFonts"));
            var fonts = previous is null ? new XElement(W("rFonts")) : new XElement(previous);
            fonts.SetAttributeValue(W("ascii"), font);
            fonts.SetAttributeValue(W("hAnsi"), font);
            fonts.SetAttributeValue(W("asciiTheme"), null);
            fonts.SetAttributeValue(W("hAnsiTheme"), null);
            SetRunProperty(properties, "rFonts", fonts);
        }

        private void SetRunProperty(XElement properties, string name, XElement? replacement)
        {
            if (properties.Element(W(name)) is { } previous)
            {
                if (replacement is null)
                    previous.Remove();
                else
                    previous.ReplaceWith(replacement);
            }
            else if (replacement is not null)
            {
                var rank = Array.IndexOf(RunPropertyOrder, name);
                var later = properties.Elements().FirstOrDefault(property => Array.IndexOf(RunPropertyOrder, property.Name.LocalName) > rank);
                if (later is null)
                    properties.Add(replacement);
                else
                    later.AddBeforeSelf(replacement);
            }
        }

        private void ReplaceRunText(XElement result, XElement? properties, string text)
        {
            var offset = 0;
            var start = 0;
            foreach (var child in result.Elements().Where(child => child != properties).ToArray())
            {
                child.Remove();
                if (IsRenderedPageBreak(child))
                {
                    var end = Math.Min(offset, text.Length);
                    if (end > 0 && end < text.Length && char.IsLowSurrogate(text[end]))
                        end--;
                    result.Add(TextElements(text[start..end]), child);
                    start = end;
                }
                else
                {
                    offset += child.Name == W("t") ? NormalizeLineBreaks(child.Value).Length : 1;
                }
            }
            result.Add(TextElements(text[start..]));
        }
    }
}
