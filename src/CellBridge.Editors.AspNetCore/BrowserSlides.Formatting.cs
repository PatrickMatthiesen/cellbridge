using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private const int MaxFormatFontSize = 400;
    private const int MaxCharacterSpacing = 4000;

    private static void ValidateFormat(BrowserSlideFormat? format)
    {
        if (format?.FontSize is { } size && (!double.IsFinite(size) || size is < 1 or > MaxFormatFontSize))
            throw new InvalidDataException("Choose a font size from 1 to 400 points.");
        if (format?.CharacterSpacing is { } spacing &&
            (!double.IsFinite(spacing) || spacing is < -MaxCharacterSpacing or > MaxCharacterSpacing))
            throw new InvalidDataException("Choose character spacing from -4,000 to 4,000 points.");
        if (format?.Color is { } color && (color.Length != 7 || color[0] != '#' || !IsRgb(color[1..])))
            throw new InvalidDataException("Use a text color in #RRGGBB format.");
        if (format?.Align is { } align && AlignmentAttribute(align) is null)
            throw new InvalidDataException("Choose a supported paragraph alignment.");
        if (format?.List is { } list && list is not ("bullet" or "number" or "none"))
            throw new InvalidDataException("Choose a supported paragraph list type.");
        if (format?.FontFamily is { Length: > 0 } family)
        {
            if (family.Length > 128 || family.AsSpan().Trim().Length != family.Length ||
                family[0] == '+' || family.Any(char.IsControl))
                throw new InvalidDataException("Use a font family name of 1 to 128 characters.");
            VerifyTextCharacters(family);
        }
    }

    private static string? AlignmentAttribute(string align) => align switch
    {
        "left" => "l",
        "center" => "ctr",
        "right" => "r",
        "just" or "justLow" or "dist" or "thaiDist" => align,
        _ => null
    };

    private static bool IsRgb(string? value) => value?.Length == 6 && value.All(Uri.IsHexDigit);

    private sealed class ParagraphFingerprint : IDisposable
    {
        private const int ChunkSize = 4096;
        private readonly IncrementalHash _hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        private readonly MemoryStream _buffer = new(ChunkSize);
        private XElement? _lastRunProperties;
        private XElement? _lastNamespaceScope;
        private string? _lastRunXml;

        internal ParagraphFingerprint() => Writer = new BinaryWriter(_buffer);

        internal BinaryWriter Writer { get; }

        internal void WriteProperties(XElement? properties, bool cacheRun)
        {
            Writer.Write(properties is null ? "" : cacheRun ? RunXml(properties) : properties.ToString(SaveOptions.DisableFormatting));
        }

        internal void FlushIfFull()
        {
            if (_buffer.Length >= ChunkSize)
                Flush();
        }

        internal string Finish()
        {
            Flush();
            Span<byte> digest = stackalloc byte[32];
            _hash.GetHashAndReset(digest);
            return Convert.ToHexStringLower(digest);
        }

        private void Flush()
        {
            _hash.AppendData(_buffer.GetBuffer().AsSpan(0, (int)_buffer.Length));
            _buffer.SetLength(0);
            if (_buffer.Capacity > ChunkSize * 4)
                _buffer.Capacity = ChunkSize;
        }

        private string RunXml(XElement properties)
        {
            // Reuse the exact XML for repeated empty run properties under the same namespace declarations.
            if (!properties.IsEmpty || properties.Attributes().Any(attribute =>
                    attribute.IsNamespaceDeclaration || attribute.Name.Namespace != XNamespace.None))
                return properties.ToString(SaveOptions.DisableFormatting);

            var scope = NamespaceScope(properties);
            if (scope == _lastNamespaceScope && properties.Name == _lastRunProperties?.Name &&
                SameAttributes(properties, _lastRunProperties))
                return _lastRunXml!;

            var xml = properties.ToString(SaveOptions.DisableFormatting);
            if (xml.Length <= ChunkSize)
            {
                _lastRunProperties = properties;
                _lastNamespaceScope = scope;
                _lastRunXml = xml;
            }
            return xml;
        }

        private static XElement? NamespaceScope(XElement properties)
        {
            for (var ancestor = properties.Parent; ancestor is not null; ancestor = ancestor.Parent)
            {
                for (var attribute = ancestor.FirstAttribute; attribute is not null; attribute = attribute.NextAttribute)
                {
                    if (attribute.IsNamespaceDeclaration)
                        return ancestor;
                }
            }
            return null;
        }

        private static bool SameAttributes(XElement left, XElement right)
        {
            var other = right.FirstAttribute;
            for (var attribute = left.FirstAttribute; attribute is not null; attribute = attribute.NextAttribute)
            {
                if (other is null || attribute.Name != other.Name || attribute.Value != other.Value)
                    return false;
                other = other.NextAttribute;
            }
            return other is null;
        }

        public void Dispose()
        {
            _hash.Dispose();
            Writer.Dispose();
        }
    }

    private sealed partial class Deck
    {
        private readonly Dictionary<XElement, byte[]> _inheritedFormatHashes = [];
        private readonly Dictionary<string, ThemeFormatting> _themes = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<Slide, Dictionary<string, string>> _themeColorMaps = [];

        private sealed record ThemeFormatting(XElement? Styles, Dictionary<string, XElement?> Colors,
            string? MajorTypeface, string? MinorTypeface);

        private readonly record struct RunFormat(bool Bold, bool Italic, double FontSize, string? Color, XElement? Fill,
            bool? Underline, string? FontFamily, bool? Strike, double? CharacterSpacing);

        private XElement?[] ParagraphStyles(XElement paragraph, XElement body, ShapeFormatting shape)
        {
            var properties = paragraph.Element(A + "pPr");
            var level = Math.Clamp(Number(properties, "lvl") ?? 0, 0, 8);
            var levelName = A + $"lvl{level + 1}pPr";
            var layout = shape.Layout?.Element(P + "txBody");
            var master = shape.Master?.Element(P + "txBody");
            var defaults = _presentation.Element(P + "defaultTextStyle");
            return
            [
                properties,
                body.Element(A + "lstStyle")?.Element(levelName),
                body.Element(A + "lstStyle")?.Element(A + "defPPr"),
                layout?.Element(A + "lstStyle")?.Element(levelName),
                layout?.Element(A + "lstStyle")?.Element(A + "defPPr"),
                layout?.Element(A + "p")?.Element(A + "pPr"),
                master?.Element(A + "lstStyle")?.Element(levelName),
                master?.Element(A + "lstStyle")?.Element(A + "defPPr"),
                master?.Element(A + "p")?.Element(A + "pPr"),
                shape.MasterStyle?.Element(levelName),
                shape.MasterStyle?.Element(A + "defPPr"),
                defaults?.Element(levelName),
                defaults?.Element(A + "defPPr")
            ];
        }

        private (BrowserSlideFormat? Format, string? Fingerprint, string[]? MixedProperties, string? Typeface) ReadParagraphFormat(
            Slide slide, XElement paragraph, XElement body, ShapeFormatting shape, ParagraphFingerprint? fingerprint)
        {
            var paragraphStyles = ParagraphStyles(paragraph, body, shape);
            var alignment = FirstAttribute(paragraphStyles, "algn");
            var align = alignment switch
            {
                null or "l" => "left",
                "ctr" => "center",
                "r" => "right",
                "just" or "justLow" or "dist" or "thaiDist" => alignment,
                _ => null
            };
            var runDefaults = paragraphStyles.Select(style => style?.Element(A + "defRPr")).OfType<XElement>().ToArray();
            var inheritedSize = FontSize(runDefaults) ?? (shape.IsTitle ? 36 : 24);
            var inheritedBold = FirstAttribute(runDefaults, "b");
            var inheritedItalic = FirstAttribute(runDefaults, "i");
            var inheritedUnderline = FirstAttribute(runDefaults, "u");
            var inheritedStrike = FirstAttribute(runDefaults, "strike");
            var inheritedSpacing = ReadCharacterSpacing(FirstAttribute(runDefaults, "spc"));
            var inheritedTypeface = ResolveTypeface(slide, runDefaults.Select(LatinTypeface)
                .FirstOrDefault(name => name is not null), shape.FontReference);
            var inheritedFill = runDefaults.Select(FindFill).FirstOrDefault(fill => fill is not null);
            var inheritedColor = ResolveColor(slide, inheritedFill, shape.FontReference);
            var inheritedFormat = new RunFormat(IsOn(inheritedBold), IsOn(inheritedItalic), inheritedSize, inheritedColor,
                inheritedFill, UnderlineValue(inheritedUnderline), inheritedTypeface, StrikeValue(inheritedStrike), inheritedSpacing);
            if (fingerprint is not null)
            {
                var writer = fingerprint.Writer;
                writer.Write(alignment ?? "");
                var paragraphDefaults = paragraphStyles[0]?.Element(A + "defRPr");
                WriteRunFormat(fingerprint, paragraphDefaults, inheritedFormat);
                writer.Write(runDefaults.Length - (paragraphDefaults is null ? 0 : 1));
                foreach (var style in runDefaults)
                {
                    if (style != paragraphDefaults)
                        writer.Write(InheritedFormatHash(style));
                }
                writer.Write(shape.FontReference is not null);
                if (shape.FontReference is { } fontReference)
                    writer.Write(InheritedFormatHash(fontReference));
            }

            var end = paragraph.Element(A + "endParaRPr");
            var endFormat = ReadRun(end);
            if (fingerprint is not null)
                WriteRunFormat(fingerprint, end, endFormat);
            RunFormat? first = null;
            RunFormat? firstRun = null;
            RunFormat? firstBreak = null;
            bool mixedBold = false, mixedItalic = false, mixedColor = false, mixedSize = false;
            bool mixedUnderline = false, mixedFontFamily = false, mixedStrike = false, mixedSpacing = false;
            foreach (var run in paragraph.Elements())
            {
                var isTextRun = run.Name == A + "r" || run.Name == A + "fld";
                if (!isTextRun && run.Name != A + "br")
                    continue;

                var runProperties = run.Element(A + "rPr");
                var format = ReadRun(runProperties);
                var length = run.Element(A + "t")?.Value.Length ?? 0;
                if (fingerprint is not null)
                {
                    fingerprint.Writer.Write(run.Name.LocalName);
                    fingerprint.Writer.Write(length);
                    WriteRunFormat(fingerprint, runProperties, format, cacheRun: true);
                }
                if (!isTextRun)
                {
                    firstBreak ??= format;
                    continue;
                }
                firstRun ??= format;
                if (length == 0)
                    continue;
                if (first is not { } firstFormat)
                {
                    first = format;
                    continue;
                }

                if (fingerprint is not null)
                {
                    mixedBold |= format.Bold != firstFormat.Bold;
                    mixedItalic |= format.Italic != firstFormat.Italic;
                    mixedColor |= format.Color != firstFormat.Color || format.Color is null && !XNode.DeepEquals(format.Fill, firstFormat.Fill);
                    mixedSize |= format.FontSize != firstFormat.FontSize;
                    mixedUnderline |= (format.Underline == true) != (firstFormat.Underline == true);
                    mixedFontFamily |= !string.Equals(format.FontFamily, firstFormat.FontFamily, StringComparison.OrdinalIgnoreCase);
                    mixedStrike |= (format.Strike == true) != (firstFormat.Strike == true);
                    mixedSpacing |= format.CharacterSpacing.GetValueOrDefault() != firstFormat.CharacterSpacing.GetValueOrDefault();
                }
            }

            if (fingerprint is null)
                return default;

            List<string> mixedProperties = [];
            if (mixedBold) mixedProperties.Add("bold");
            if (mixedItalic) mixedProperties.Add("italic");
            if (mixedColor) mixedProperties.Add("color");
            if (mixedSize) mixedProperties.Add("fontSize");
            if (mixedUnderline) mixedProperties.Add("underline");
            if (mixedFontFamily) mixedProperties.Add("fontFamily");
            if (mixedStrike) mixedProperties.Add("strike");
            if (mixedSpacing) mixedProperties.Add("characterSpacing");

            // End paragraph properties are the insertion style when the paragraph has no visible text.
            var formatForPreview = first ?? (end is not null ? endFormat : firstRun ?? firstBreak ?? inheritedFormat);
            var list = ReadParagraphList(paragraphStyles);
            if (list.Marker is { } marker && list.Kind != "none")
            {
                fingerprint.Writer.Write("list");
                fingerprint.Writer.Write(InheritedFormatHash(marker));
            }
            return (new BrowserSlideFormat(formatForPreview.Bold, formatForPreview.Italic, formatForPreview.FontSize,
                formatForPreview.Color, align, formatForPreview.Underline, formatForPreview.FontFamily,
                formatForPreview.Strike, list.Kind, formatForPreview.CharacterSpacing),
                fingerprint.Finish(), mixedProperties.Count == 0 ? null : mixedProperties.ToArray(), formatForPreview.FontFamily);

            RunFormat ReadRun(XElement? run)
            {
                var fill = FindFill(run);
                return new RunFormat(
                    IsOn((string?)run?.Attribute("b") ?? inheritedBold),
                    IsOn((string?)run?.Attribute("i") ?? inheritedItalic),
                    FontSize(run) ?? inheritedSize,
                    fill is null ? inheritedColor : ResolveColor(slide, fill, shape.FontReference),
                    fill ?? inheritedFill,
                    UnderlineValue((string?)run?.Attribute("u") ?? inheritedUnderline),
                    LatinTypeface(run) is { } font ? ResolveTypeface(slide, font, shape.FontReference) : inheritedTypeface,
                    StrikeValue((string?)run?.Attribute("strike") ?? inheritedStrike),
                    ReadCharacterSpacing((string?)run?.Attribute("spc")) ?? inheritedSpacing);
            }
        }

        private static void WriteRunFormat(ParagraphFingerprint fingerprint, XElement? run, RunFormat format, bool cacheRun = false)
        {
            fingerprint.WriteProperties(run, cacheRun);
            var writer = fingerprint.Writer;
            writer.Write(format.Bold);
            writer.Write(format.Italic);
            writer.Write(format.Color ?? "");
            writer.Write(format.FontSize);
            fingerprint.FlushIfFull();
        }

        private string? LatinTypeface(XElement? properties) => (string?)properties?.Element(A + "latin")?.Attribute("typeface");

        private static bool? UnderlineValue(string? value) => value switch
        {
            null => null,
            "none" => false,
            _ => true
        };

        private static bool? StrikeValue(string? value) => value switch
        {
            "noStrike" => false,
            "sngStrike" or "dblStrike" => true,
            _ => null
        };

        private string? ResolveTypeface(Slide slide, string? typeface, XElement? reference)
        {
            if (string.IsNullOrEmpty(typeface))
                typeface = (string?)reference?.Attribute("idx") == "major" ? "+mj-lt" : "+mn-lt";
            if (typeface is "+mj-lt" or "+mn-lt")
            {
                if (slide.Layout?.ThemePath is not { } theme)
                    return null;
                var fonts = ReadTheme(theme);
                typeface = typeface == "+mj-lt" ? fonts.MajorTypeface : fonts.MinorTypeface;
            }
            return typeface?.Length is > 0 and <= 128 ? typeface : null;
        }

        private byte[] InheritedFormatHash(XElement style)
        {
            if (!_inheritedFormatHashes.TryGetValue(style, out var hash))
            {
                hash = SHA256.HashData(Encoding.UTF8.GetBytes(style.ToString(SaveOptions.DisableFormatting)));
                _inheritedFormatHashes.Add(style, hash);
            }
            return hash;
        }

        private static string? FirstAttribute(IEnumerable<XElement?> styles, string name) =>
            styles.Select(style => (string?)style?.Attribute(name)).FirstOrDefault(value => value is not null);

        private static double? FontSize(IEnumerable<XElement> styles) =>
            styles.Select(FontSize).FirstOrDefault(value => value is not null);

        private static double? FontSize(XElement? properties) =>
            Number(properties, "sz") is >= 100 and <= 400_000 and { } size ? size / 100d : null;

        private static double? ReadCharacterSpacing(string? value) =>
            int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var spacing) &&
            spacing is >= -MaxCharacterSpacing * 100 and <= MaxCharacterSpacing * 100 ? spacing / 100d : null;

        private XElement? FontReference(XElement? shape) => shape?.Element(P + "style")?.Element(A + "fontRef");

        private XElement? FindFill(XElement? properties) => properties?.Elements().FirstOrDefault(IsFill);

        private bool IsFill(XElement element) => element.Name.Namespace == A && element.Name.LocalName is
            "solidFill" or "noFill" or "gradFill" or "blipFill" or "pattFill" or "grpFill";

        private string? ResolveColor(Slide slide, XElement? fill, XElement? fontReference)
        {
            var color = fill is null ? fontReference?.Elements().FirstOrDefault()
                : fill.Name == A + "solidFill" ? fill.Elements().FirstOrDefault()
                : null;
            if (color?.HasElements == false && color.Name == A + "schemeClr")
            {
                if ((string?)color.Attribute("val") == "phClr")
                    color = fontReference?.Elements().FirstOrDefault();
                if (color?.HasElements == false && color.Name == A + "schemeClr")
                    color = ThemeColor(slide, (string?)color.Attribute("val"));
            }

            if (color is null || color.HasElements)
                return null;
            var rgb = color.Name == A + "srgbClr" ? (string?)color.Attribute("val")
                : color.Name == A + "sysClr" ? (string?)color.Attribute("lastClr")
                : null;
            return IsRgb(rgb) ? "#" + rgb!.ToLowerInvariant() : null;
        }

        private string? ResolveDrawingColor(Slide slide, XElement? color, XElement? placeholder)
        {
            var baseColor = color?.Name == A + "schemeClr" ? ThemeColor(slide, (string?)color.Attribute("val")) : color;
            var rgb = baseColor?.Name == A + "srgbClr" ? (string?)baseColor.Attribute("val")
                : baseColor?.Name == A + "sysClr" ? (string?)baseColor.Attribute("lastClr")
                : null;
            if (!IsRgb(rgb))
                return null;

            var red = Convert.ToInt32(rgb![..2], 16) / 255d;
            var green = Convert.ToInt32(rgb[2..4], 16) / 255d;
            var blue = Convert.ToInt32(rgb[4..], 16) / 255d;
            var alpha = 1d;
            XElement?[] sources = color == placeholder ? [baseColor, color == baseColor ? null : color] :
                [baseColor, color == baseColor ? null : color, placeholder];
            foreach (var transform in sources.OfType<XElement>().SelectMany(element => element.Elements()))
            {
                if (Number(transform, "val") is not { } value || transform.Name.Namespace != A)
                    return null;
                var ratio = value / 100_000d;
                switch (transform.Name.LocalName)
                {
                    case "alpha": alpha = ratio; break;
                    case "alphaMod": alpha *= ratio; break;
                    case "alphaOff": alpha += ratio; break;
                    case "tint":
                        red = 1 - (1 - red) * ratio;
                        green = 1 - (1 - green) * ratio;
                        blue = 1 - (1 - blue) * ratio;
                        break;
                    case "shade":
                        red *= ratio;
                        green *= ratio;
                        blue *= ratio;
                        break;
                    default: return null;
                }
            }
            static int Channel(double value) => (int)Math.Round(Math.Clamp(value, 0, 1) * 255);
            var result = $"#{Channel(red):x2}{Channel(green):x2}{Channel(blue):x2}";
            return alpha == 1d ? result : result + $"{Channel(alpha):x2}";
        }

        private XElement? ThemeColor(Slide slide, string? color)
        {
            if (slide.Layout is not { ThemePath: { } theme } layout || string.IsNullOrEmpty(color))
                return null;
            if (!_themeColorMaps.TryGetValue(slide, out var colors))
            {
                var layoutRoot = Root(layout.Path, P + "sldLayout");
                var masterRoot = layout.MasterPath is { } master ? Root(master, P + "sldMaster") : null;
                var map = slide.Tree.Parent!.Parent!.Element(P + "clrMapOvr")?.Element(A + "overrideClrMapping") ??
                    layoutRoot.Element(P + "clrMapOvr")?.Element(A + "overrideClrMapping") ?? masterRoot?.Element(P + "clrMap");
                colors = new Dictionary<string, string>(StringComparer.Ordinal);
                foreach (var attribute in map?.Attributes() ?? [])
                    colors.TryAdd(attribute.Name.LocalName, attribute.Value);
                _themeColorMaps.Add(slide, colors);
            }
            return ReadTheme(theme).Colors.GetValueOrDefault(colors.GetValueOrDefault(color, color));
        }

        private ThemeFormatting ReadTheme(string path)
        {
            if (_themes.TryGetValue(path, out var theme))
                return theme;
            var elements = Root(path, A + "theme").Element(A + "themeElements");
            var colors = new Dictionary<string, XElement?>(StringComparer.Ordinal);
            foreach (var color in elements?.Element(A + "clrScheme")?.Elements() ?? [])
            {
                if (color.Name.Namespace == A)
                    colors.TryAdd(color.Name.LocalName, color.Elements().FirstOrDefault());
            }
            var fonts = elements?.Element(A + "fontScheme");
            theme = new ThemeFormatting(elements?.Element(A + "fmtScheme"), colors, Typeface("majorFont"), Typeface("minorFont"));
            _themes.Add(path, theme);
            return theme;

            string? Typeface(string kind) =>
                (string?)fonts?.Element(A + kind)?.Element(A + "latin")?.Attribute("typeface");
        }

        private bool ApplyFormat(XElement paragraph, BrowserSlideFormat? format, XElement body, ShapeFormatting shape)
        {
            if (format is null)
                return false;

            var list = format.List is null ? default : ReadParagraphList(ParagraphStyles(paragraph, body, shape));
            if (list.Unsupported)
                throw new InvalidDataException("Open this paragraph in PowerPoint to change its list formatting.");
            var listKind = format.List == list.Kind ? null : format.List;
            var changed = false;
            if (format.FontFamily == "")
            {
                foreach (var child in paragraph.Elements())
                {
                    var runProperties = child.Name == A + "pPr" ? child.Element(A + "defRPr")
                        : child.Name == A + "endParaRPr" ? child
                        : child.Element(A + "rPr");
                    if (runProperties?.Element(A + "latin") is { } latin)
                    {
                        latin.Remove();
                        changed = true;
                    }
                }
                format = format with { FontFamily = null };
            }
            var hasRunFormat = format is not
                { Bold: null, Italic: null, FontSize: null, Color: null, Underline: null, FontFamily: null, Strike: null,
                    CharacterSpacing: null };
            if (!hasRunFormat && format.Align is null && listKind is null)
                return changed;

            var properties = paragraph.Element(A + "pPr");
            if (properties is null)
            {
                properties = new XElement(A + "pPr");
                paragraph.AddFirst(properties);
            }

            changed |= format.Align is { } align && SetAttribute(properties, "algn", AlignmentAttribute(align)!);
            if (listKind is not null)
            {
                SetParagraphList(properties, list.Marker, listKind);
                changed = true;
            }
            if (!hasRunFormat)
                return changed;

            var defaults = properties.Element(A + "defRPr");
            if (defaults is null)
            {
                defaults = new XElement(A + "defRPr");
                if (properties.Element(A + "extLst") is { } extension)
                    extension.AddBeforeSelf(defaults);
                else
                    properties.Add(defaults);
            }
            changed |= SetRunFormat(defaults, format);
            foreach (var run in paragraph.Elements(A + "r"))
            {
                var runProperties = run.Element(A + "rPr");
                if (runProperties is null)
                {
                    runProperties = new XElement(A + "rPr");
                    run.AddFirst(runProperties);
                }
                changed |= SetRunFormat(runProperties, format);
            }
            foreach (var lineBreak in paragraph.Elements(A + "br"))
            {
                if (lineBreak.Element(A + "rPr") is { } breakProperties)
                    changed |= SetRunFormat(breakProperties, format);
            }
            if (paragraph.Element(A + "endParaRPr") is { } end)
                changed |= SetRunFormat(end, format);
            return changed;
        }

        private bool SetRunFormat(XElement properties, BrowserSlideFormat format)
        {
            var changed = format.Bold is { } bold && SetAttribute(properties, "b", bold ? "1" : "0");
            changed |= format.Italic is { } italic && SetAttribute(properties, "i", italic ? "1" : "0");
            changed |= format.FontSize is { } size && SetAttribute(properties, "sz",
                Math.Round(size * 100, MidpointRounding.AwayFromZero).ToString("0", CultureInfo.InvariantCulture));
            changed |= format.CharacterSpacing is { } spacing && SetAttribute(properties, "spc",
                Math.Round(spacing * 100, MidpointRounding.AwayFromZero).ToString("0", CultureInfo.InvariantCulture));
            if (format.Underline is { } underline && UnderlineValue((string?)properties.Attribute("u")) != underline)
                changed |= SetAttribute(properties, "u", underline ? "sng" : "none");
            if (format.Strike is { } strike && StrikeValue((string?)properties.Attribute("strike")) != strike)
                changed |= SetAttribute(properties, "strike", strike ? "sngStrike" : "noStrike");
            if (format.FontFamily is { } family)
            {
                var latin = properties.Element(A + "latin");
                if (latin is null)
                {
                    latin = new XElement(A + "latin");
                    var following = properties.Elements().FirstOrDefault(element => element.Name.Namespace == A &&
                        element.Name.LocalName is "ea" or "cs" or "sym" or "hlinkClick" or "hlinkMouseOver" or "rtl" or "extLst");
                    if (following is null)
                        properties.Add(latin);
                    else
                        following.AddBeforeSelf(latin);
                }
                changed |= SetAttribute(latin, "typeface", family);
            }
            if (format.Color is not { } color)
                return changed;

            var fill = new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", color[1..].ToUpperInvariant())));
            var existing = FindFill(properties);
            if (XNode.DeepEquals(existing, fill))
                return changed;
            if (existing is not null)
                existing.ReplaceWith(fill);
            else if (properties.Element(A + "ln") is { } outline)
                outline.AddAfterSelf(fill);
            else
                properties.AddFirst(fill);
            return true;
        }

        private static bool SetAttribute(XElement element, string name, string value)
        {
            if ((string?)element.Attribute(name) == value)
                return false;
            element.SetAttributeValue(name, value);
            return true;
        }
    }
}
