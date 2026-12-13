using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserSlides
{
    private const int MaxFormatFontSize = 400;

    private static void ValidateFormat(BrowserSlideFormat? format)
    {
        if (format?.FontSize is { } size && (!double.IsFinite(size) || size is < 1 or > MaxFormatFontSize))
            throw new InvalidDataException("Choose a font size from 1 to 400 points.");
        if (format?.Color is { } color && (color.Length != 7 || color[0] != '#' || !IsRgb(color[1..])))
            throw new InvalidDataException("Use a text color in #RRGGBB format.");
        if (format?.Align is { } align && AlignmentAttribute(align) is null)
            throw new InvalidDataException("Choose a supported paragraph alignment.");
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

    private sealed partial class Deck
    {
        private readonly Dictionary<XElement, byte[]> _inheritedFormatHashes = [];

        private (BrowserSlideFormat Format, string Fingerprint, string[]? MixedProperties) ReadParagraphFormat(
            Slide slide, XElement paragraph, XElement body, ShapeFormatting shape)
        {
            var properties = paragraph.Element(A + "pPr");
            var level = Math.Clamp(Number(properties, "lvl") ?? 0, 0, 8);
            var levelName = A + $"lvl{level + 1}pPr";
            var layout = shape.Layout?.Element(P + "txBody");
            var master = shape.Master?.Element(P + "txBody");
            var defaults = _presentation.Element(P + "defaultTextStyle");
            XElement?[] paragraphStyles =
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
            var inheritedFill = runDefaults.Select(FindFill).FirstOrDefault(fill => fill is not null);
            var inheritedColor = ResolveColor(slide, inheritedFill, shape.FontReference);
            var inheritedFormat = new BrowserSlideFormat(IsOn(inheritedBold), IsOn(inheritedItalic), inheritedSize, inheritedColor, align);

            using var hash = SHA256.Create();
            using var stream = new CryptoStream(Stream.Null, hash, CryptoStreamMode.Write);
            using var fingerprint = new BinaryWriter(stream);
            fingerprint.Write(alignment ?? "");
            var paragraphDefaults = properties?.Element(A + "defRPr");
            WriteRunFormat(paragraphDefaults, inheritedFormat);
            fingerprint.Write(runDefaults.Length - (paragraphDefaults is null ? 0 : 1));
            foreach (var style in runDefaults)
            {
                if (style != paragraphDefaults)
                    fingerprint.Write(InheritedFormatHash(style));
            }
            fingerprint.Write(shape.FontReference is not null);
            if (shape.FontReference is { } fontReference)
                fingerprint.Write(InheritedFormatHash(fontReference));

            var end = paragraph.Element(A + "endParaRPr");
            var endFormat = ReadRun(end).Format;
            WriteRunFormat(end, endFormat);

            BrowserSlideFormat? first = null;
            BrowserSlideFormat? firstRun = null;
            XElement? firstFill = null;
            bool mixedBold = false, mixedItalic = false, mixedColor = false, mixedSize = false;
            foreach (var run in paragraph.Elements())
            {
                var isTextRun = run.Name == A + "r" || run.Name == A + "fld";
                if (!isTextRun && run.Name != A + "br")
                    continue;

                var runProperties = run.Element(A + "rPr");
                var (format, fill) = ReadRun(runProperties);
                var length = run.Element(A + "t")?.Value.Length ?? 0;
                fingerprint.Write(run.Name.LocalName);
                fingerprint.Write(length);
                WriteRunFormat(runProperties, format);
                if (!isTextRun)
                    continue;
                firstRun ??= format;
                if (length == 0)
                    continue;
                if (first is null)
                {
                    first = format;
                    firstFill = fill;
                    continue;
                }

                mixedBold |= format.Bold != first.Bold;
                mixedItalic |= format.Italic != first.Italic;
                mixedColor |= format.Color != first.Color || format.Color is null && !XNode.DeepEquals(fill, firstFill);
                mixedSize |= format.FontSize != first.FontSize;
            }

            List<string> mixedProperties = [];
            if (mixedBold) mixedProperties.Add("bold");
            if (mixedItalic) mixedProperties.Add("italic");
            if (mixedColor) mixedProperties.Add("color");
            if (mixedSize) mixedProperties.Add("fontSize");

            stream.FlushFinalBlock();
            // End paragraph properties are the insertion style when the paragraph has no visible text.
            var formatForPreview = first ?? (end is not null ? endFormat : firstRun ?? inheritedFormat);
            return (formatForPreview, Convert.ToHexStringLower(hash.Hash!),
                mixedProperties.Count == 0 ? null : mixedProperties.ToArray());

            void WriteRunFormat(XElement? run, BrowserSlideFormat format)
            {
                fingerprint.Write(run?.ToString(SaveOptions.DisableFormatting) ?? "");
                fingerprint.Write(format.Bold!.Value);
                fingerprint.Write(format.Italic!.Value);
                fingerprint.Write(format.Color ?? "");
                fingerprint.Write(format.FontSize!.Value);
            }

            (BrowserSlideFormat Format, XElement? Fill) ReadRun(XElement? run)
            {
                var fill = FindFill(run);
                var format = new BrowserSlideFormat(
                    IsOn((string?)run?.Attribute("b") ?? inheritedBold),
                    IsOn((string?)run?.Attribute("i") ?? inheritedItalic),
                    FontSize(run) ?? inheritedSize,
                    fill is null ? inheritedColor : ResolveColor(slide, fill, shape.FontReference),
                    align);
                return (format, fill ?? inheritedFill);
            }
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

        private XElement? ThemeColor(Slide slide, string? color)
        {
            if (slide.Layout is not { ThemePath: { } theme } layout || string.IsNullOrEmpty(color))
                return null;
            var layoutRoot = Root(layout.Path, P + "sldLayout");
            var masterRoot = layout.MasterPath is { } master ? Root(master, P + "sldMaster") : null;
            var map = slide.Tree.Parent!.Parent!.Element(P + "clrMapOvr")?.Element(A + "overrideClrMapping") ??
                layoutRoot.Element(P + "clrMapOvr")?.Element(A + "overrideClrMapping") ?? masterRoot?.Element(P + "clrMap");
            var schemeColor = (string?)map?.Attributes().FirstOrDefault(attribute => attribute.Name.LocalName == color) ?? color;
            var scheme = Root(theme, A + "theme").Element(A + "themeElements")?.Element(A + "clrScheme");
            return scheme?.Elements().FirstOrDefault(element => element.Name.Namespace == A &&
                element.Name.LocalName == schemeColor)?.Elements().FirstOrDefault();
        }

        private bool ApplyFormat(XElement paragraph, BrowserSlideFormat? format)
        {
            if (format is null || format is { Bold: null, Italic: null, FontSize: null, Color: null, Align: null })
                return false;

            var properties = paragraph.Element(A + "pPr");
            if (properties is null)
            {
                properties = new XElement(A + "pPr");
                paragraph.AddFirst(properties);
            }

            var changed = format.Align is { } align && SetAttribute(properties, "algn", AlignmentAttribute(align)!);
            if (format is { Bold: null, Italic: null, FontSize: null, Color: null })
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
