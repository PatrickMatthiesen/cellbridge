using System.Xml;

namespace CellBridge.AspNetCore;

internal static partial class OcsWordDefaultsXml
{
    private enum ThemeFamily { None, Major, Minor }
    private enum FontScript { Latin, EastAsian, Complex }

    private readonly record struct FontChoice(string? Face, ThemeFamily Family = ThemeFamily.None,
        FontScript Script = FontScript.Latin);
    private sealed record ThemeFonts(string? Latin, string? EastAsian, string? Complex);

    private static void ReadFontProperties(Part part, Properties properties)
    {
        part.Attributes("ascii", "hAnsi", "eastAsia", "cs", "asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme", "hint");
        if (part.Attribute("hint") is not (null or "default"))
            throw Invalid("inherited font script hint");

        properties.Ascii = ReadFontChoice(part, "ascii", "asciiTheme", FontScript.Latin) ?? properties.Ascii;
        properties.HighAnsi = ReadFontChoice(part, "hAnsi", "hAnsiTheme", FontScript.Latin) ?? properties.HighAnsi;
        properties.EastAsian = ReadFontChoice(part, "eastAsia", "eastAsiaTheme", FontScript.EastAsian) ?? properties.EastAsian;
        properties.Complex = ReadFontChoice(part, "cs", "cstheme", FontScript.Complex) ?? properties.Complex;
    }

    private static FontChoice? ReadFontChoice(Part part, string directName, string themeName, FontScript slot)
    {
        if (part.Attribute(themeName) is not { } theme)
            return part.Attribute(directName) is { } face ? new(FontName(face)) : null;

        var family = theme switch
        {
            "majorAscii" or "majorHAnsi" or "majorEastAsia" or "majorBidi" => ThemeFamily.Major,
            "minorAscii" or "minorHAnsi" or "minorEastAsia" or "minorBidi" => ThemeFamily.Minor,
            _ => throw Invalid("theme font identifier")
        };
        var script = theme[5..] switch
        {
            "EastAsia" => FontScript.EastAsian,
            "Bidi" => FontScript.Complex,
            _ => FontScript.Latin
        };
        if (script != FontScript.Latin && script != slot)
            throw Invalid("theme font script");
        return new(null, family, script);
    }

    private static string ResolveFont(Properties properties, Stream? theme, string baseline, CancellationToken ct)
    {
        (ThemeFonts? Major, ThemeFonts? Minor) themeFonts = default;
        if (UsesTheme(properties.Ascii) || UsesTheme(properties.HighAnsi) || UsesTheme(properties.EastAsian) ||
            UsesTheme(properties.Complex))
        {
            if (theme is null)
                throw Invalid("missing theme for inherited font");
            themeFonts = ReadTheme(theme, ct);
        }

        string? ascii = Resolve(properties.Ascii);
        string? highAnsi = Resolve(properties.HighAnsi);
        var latin = ascii ?? highAnsi ?? baseline;
        CheckConsistent(highAnsi, latin);
        CheckConsistent(Resolve(properties.EastAsian), latin);
        CheckConsistent(Resolve(properties.Complex), latin);
        return latin;

        string? Resolve(FontChoice? choice)
        {
            if (choice is not { } font)
                return null;
            if (font.Family == ThemeFamily.None)
                return font.Face;
            var fonts = (font.Family == ThemeFamily.Major ? themeFonts.Major : themeFonts.Minor)
                ?? throw Invalid("missing theme font group");
            return font.Script switch
            {
                FontScript.Latin => fonts.Latin ?? throw Invalid("missing theme Latin font"),
                FontScript.EastAsian => fonts.EastAsian,
                _ => fonts.Complex
            };
        }
    }

    private static bool UsesTheme(FontChoice? choice) => choice is { Family: not ThemeFamily.None };

    private static void CheckConsistent(string? face, string latin)
    {
        if (face is not null && !string.Equals(face, latin, StringComparison.OrdinalIgnoreCase))
            throw Invalid("inherited font faces differ across character sets");
    }

    private static (ThemeFonts? Major, ThemeFonts? Minor) ReadTheme(Stream stream, CancellationToken ct)
    {
        using var part = new Part(stream, "theme", Drawing, StrictDrawing, ct);
        ThemeFonts? major = null;
        ThemeFonts? minor = null;
        var seenElements = false;
        var seenScheme = false;
        part.Children(() =>
        {
            if (!part.Is("themeElements"))
            {
                part.Skip();
                return;
            }
            if (seenElements)
                throw Invalid("duplicate theme elements");
            seenElements = true;
            part.Children(() =>
            {
                if (!part.Is("fontScheme"))
                {
                    part.Skip();
                    return;
                }
                if (seenScheme)
                    throw Invalid("duplicate theme font scheme");
                seenScheme = true;
                part.Children(() =>
                {
                    if (part.Is("majorFont") && major is null)
                        major = ReadThemeFonts(part);
                    else if (part.Is("minorFont") && minor is null)
                        minor = ReadThemeFonts(part);
                    else if (part.Is("extLst"))
                        part.Skip();
                    else
                        throw Invalid(part.Reader.Name);
                });
            });
        });
        return (major, minor);
    }

    private static ThemeFonts ReadThemeFonts(Part part)
    {
        string? latin = null, eastAsian = null, complex = null;
        var seen = new HashSet<string>(StringComparer.Ordinal);
        part.Children(() =>
        {
            if (part.Is("font") || part.Is("extLst"))
            {
                // Script-specific supplemental typefaces do not supply the Latin face.
                part.Skip();
                return;
            }

            var name = PropertyName(part, seen);
            part.Attributes("", false, ["typeface", "panose", "pitchFamily", "charset"]);
            var face = part.Reader.GetAttribute("typeface") ?? throw Invalid("missing theme typeface");
            switch (name)
            {
                case "latin":
                    latin = FontName(face);
                    break;
                case "ea":
                    eastAsian = face.Length == 0 ? null : FontName(face);
                    break;
                case "cs":
                    complex = face.Length == 0 ? null : FontName(face);
                    break;
                default:
                    throw Invalid($"theme font {name}");
            }
            part.Leaf();
        });
        return new(latin, eastAsian, complex);
    }

    private static string FontName(string face)
    {
        // A binary FFN has a one-byte record length and 39 bytes of fixed fields.
        if (face.Length is 0 or > 107 || face.Trim().Length != face.Length || face.Any(char.IsControl))
            throw Invalid("font face");
        return face;
    }
}
