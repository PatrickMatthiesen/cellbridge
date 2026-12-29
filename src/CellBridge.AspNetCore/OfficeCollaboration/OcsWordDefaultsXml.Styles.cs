using System.Globalization;
using System.Xml;

namespace CellBridge.AspNetCore;

internal static partial class OcsWordDefaultsXml
{
    private sealed class Properties
    {
        internal FontChoice? Ascii, HighAnsi, EastAsian, Complex;
        internal int? Size, ComplexSize, Kern, SpaceBefore, SpaceAfter, Line;
        internal ushort? Language;
        internal bool StandardContextualLigatures;
    }

    private static Properties ReadStyles(Stream stream, CancellationToken ct)
    {
        using var part = new Part(stream, "styles", Word, StrictWord, ct);
        part.Attributes(part.Namespace, allowIgnorable: true, []);
        var properties = new Properties();
        var seenDefaults = false;
        var seenNormal = false;
        var seenCharacterDefault = false;
        var seenStyle = false;
        part.Children(() =>
        {
            if (part.Is("docDefaults") && !seenDefaults && !seenStyle)
            {
                seenDefaults = true;
                ReadDocumentDefaults(part, properties);
                return;
            }
            if (part.Is("latentStyles") && !seenStyle)
            {
                part.Skip();
                return;
            }
            if (!part.Is("style"))
                throw Invalid(part.Reader.Name);

            seenStyle = true;
            var id = part.Attribute("styleId");
            var type = part.Attribute("type") ?? "paragraph";
            var isDefault = part.Toggle("default", false);
            if (type == "paragraph" && (isDefault || id == "Normal"))
            {
                if (seenNormal || id != "Normal")
                    throw Invalid("default paragraph style must be Normal");
                seenNormal = true;
                ReadActiveStyle(part, properties, paragraph: true);
            }
            else if (type == "character" && isDefault)
            {
                if (seenCharacterDefault)
                    throw Invalid("duplicate default character style");
                seenCharacterDefault = true;
                ReadActiveStyle(part, properties, paragraph: false);
            }
            else if (type is "paragraph" or "character" or "table" or "numbering")
                part.Skip();
            else
                throw Invalid("style type");
        });
        return properties;
    }

    private static void ReadDocumentDefaults(Part part, Properties properties)
    {
        part.Attributes();
        var seenParagraph = false;
        var seenRun = false;
        part.Children(() =>
        {
            if (part.Is("pPrDefault") && !seenParagraph)
            {
                seenParagraph = true;
                ReadPropertyContainer(part, "pPr", () => ReadParagraphProperties(part, properties));
            }
            else if (part.Is("rPrDefault") && !seenRun)
            {
                seenRun = true;
                ReadPropertyContainer(part, "rPr", () => ReadRunProperties(part, properties));
            }
            else
                throw Invalid(part.Reader.Name);
        });
    }

    private static void ReadPropertyContainer(Part part, string name, Action readProperties)
    {
        part.Attributes();
        var seen = false;
        part.Children(() =>
        {
            if (seen || !part.Is(name))
                throw Invalid(part.Reader.Name);
            seen = true;
            readProperties();
        });
    }

    private static void ReadActiveStyle(Part part, Properties properties, bool paragraph)
    {
        part.Attributes("type", "default", "styleId", "customStyle");
        var seen = new HashSet<string>(StringComparer.Ordinal);
        part.Children(() =>
        {
            var name = PropertyName(part, seen);
            switch (name)
            {
                case "pPr" when paragraph:
                    ReadParagraphProperties(part, properties);
                    break;
                case "rPr" when paragraph:
                    ReadRunProperties(part, properties);
                    break;
                case "rPr":
                    part.Attributes();
                    part.Leaf();
                    break;
                case "next" when paragraph && part.Attribute("val") == "Normal":
                case "name" or "aliases" or "uiPriority" or "rsid" or "qFormat" or
                     "semiHidden" or "unhideWhenUsed" or "hidden" or "locked":
                    part.Attributes("val");
                    part.Leaf();
                    break;
                default:
                    throw Invalid($"active style property {name}");
            }
        });
    }

    private static void ReadParagraphProperties(Part part, Properties properties)
    {
        part.Attributes();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        part.Children(() =>
        {
            switch (PropertyName(part, seen))
            {
                case "spacing":
                    part.Attributes("before", "after", "line", "lineRule", "beforeAutospacing", "afterAutospacing");
                    if (part.Attribute("lineRule") is not (null or "auto") ||
                        part.Toggle("beforeAutospacing", false) || part.Toggle("afterAutospacing", false))
                        throw Invalid("paragraph spacing requires a line multiple and explicit twips");
                    properties.SpaceBefore = part.OptionalNumber("before", 0, 31680) ?? properties.SpaceBefore;
                    properties.SpaceAfter = part.OptionalNumber("after", 0, 31680) ?? properties.SpaceAfter;
                    properties.Line = part.OptionalNumber("line", 1, 31680) ?? properties.Line;
                    break;
                case "jc" when part.Attribute("val") is "left" or "start":
                case "bidi" or "contextualSpacing" or "pageBreakBefore" or "keepNext" or "keepLines" when !part.Toggle("val", true):
                    part.Attributes("val");
                    break;
                default:
                    throw Invalid($"inherited paragraph property {part.Reader.LocalName}");
            }
            part.Leaf();
        });
    }

    private static void ReadRunProperties(Part part, Properties properties)
    {
        part.Attributes();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        part.Children(() =>
        {
            var xml = part.Reader;
            if (xml.LocalName == "ligatures" && xml.NamespaceURI == Word2010)
            {
                if (!seen.Add("ligatures"))
                    throw Invalid("duplicate ligatures setting");
                part.Attributes(Word2010, false, ["val"]);
                if (xml.GetAttribute("val", Word2010) != "standardContextual")
                    throw Invalid("unsupported inherited ligatures");
                properties.StandardContextualLigatures = true;
                part.Leaf();
                return;
            }
            switch (PropertyName(part, seen))
            {
                case "rFonts":
                    ReadFontProperties(part, properties);
                    break;
                case "sz":
                    part.Attributes("val");
                    properties.Size = part.Number("val", 2, 1638);
                    break;
                case "szCs":
                    part.Attributes("val");
                    properties.ComplexSize = part.Number("val", 2, 1638);
                    break;
                case "kern":
                    part.Attributes("val");
                    properties.Kern = part.Number("val", 0, 1638);
                    break;
                case "lang":
                    part.Attributes("val", "eastAsia", "bidi");
                    if (part.Attribute("val") is { } primary)
                        properties.Language = LanguageId(primary);
                    if (part.Attribute("eastAsia") is { } eastAsian)
                        _ = LanguageId(eastAsian);
                    if (part.Attribute("bidi") is { } bidi)
                        _ = LanguageId(bidi);
                    break;
                case "color" when part.Attribute("val") == "auto":
                case "u" when part.Attribute("val") == "none":
                case "b" or "bCs" or "i" or "iCs" or "strike" when !part.Toggle("val", true):
                    part.Attributes("val");
                    break;
                default:
                    throw Invalid($"inherited run property {part.Reader.LocalName}");
            }
            part.Leaf();
        });
    }

    private static string PropertyName(Part part, HashSet<string> seen)
    {
        var name = part.Reader.LocalName;
        if (part.Reader.NamespaceURI != part.Namespace || !seen.Add(name))
            throw Invalid($"unexpected or repeated property {part.Reader.Name}");
        return name;
    }

    private static ushort LanguageId(string tag)
    {
        if (tag.Length is 0 or > 85)
            throw Invalid("language tag length");
        try
        {
            var culture = CultureInfo.GetCultureInfo(tag);
            if (culture.Name.Length == 0)
                return tag.Equals("und", StringComparison.OrdinalIgnoreCase) ? (ushort)0 : throw Invalid("language tag");
            var lcid = culture.LCID;
            if (IsTemporaryLocale(lcid))
            {
                // Custom locale IDs cannot travel between machines. Use the primary language
                // when it has a permanent LCID, and keep the original tag in the styles part.
                var separator = tag.IndexOf('-');
                if (separator <= 0)
                    throw Invalid("unsupported language tag");
                lcid = CultureInfo.GetCultureInfo(tag[..separator]).LCID;
                if (IsTemporaryLocale(lcid))
                    throw Invalid("unsupported language tag");
            }
            return lcid is > 0 and <= ushort.MaxValue ? (ushort)lcid : throw Invalid("language identifier");
        }
        catch (CultureNotFoundException ex)
        {
            throw new InvalidDataException("Invalid Word default language tag.", ex);
        }
    }

    private static bool IsTemporaryLocale(int lcid) =>
        lcid is 0x0C00 or 0x1000 or 0x1400 || lcid is >= 0x2000 and <= 0x4C00 && (lcid & 0x03FF) == 0;
}
