using System.Xml;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

internal sealed partial class OcsWordXml
{
    // The binary SttbfFfn record length is one byte, with 39 fixed bytes and a UTF-16 terminator.
    private const int MaxFontNameLength = (byte.MaxValue - 39 - sizeof(char)) / sizeof(char);

    private static OcsWordStyle NormalizeFonts(OcsWordStyle style) =>
        style.Fonts is { Ascii: null, HighAnsi: null, EastAsia: null, ComplexScript: null, Hint: OcsWordFontHint.Default }
            ? style with { Fonts = null } : style;

    private static void ValidateFonts(OcsWordFonts fonts)
    {
        if (fonts.Hint is < OcsWordFontHint.Default or > OcsWordFontHint.ComplexScript)
            throw Invalid("direct font hint");
        ValidateFace(fonts.Ascii);
        ValidateFace(fonts.HighAnsi);
        ValidateFace(fonts.EastAsia);
        ValidateFace(fonts.ComplexScript);
    }

    private static void ValidateFace(string? face)
    {
        if (face is null)
            return;
        if (face.Length is 0 or > MaxFontNameLength || face.AsSpan().Trim().Length != face.Length)
            throw Invalid("direct font name");
        for (var i = 0; i < face.Length; i++)
        {
            if (!char.IsControl(face[i]) && XmlConvert.IsXmlChar(face[i]))
                continue;
            if (i + 1 == face.Length || !char.IsSurrogatePair(face[i], face[i + 1]))
                throw Invalid("direct font name character");
            i++;
        }
    }

    private sealed partial class Parser
    {
        private OcsWordFonts ReadFonts()
        {
            var hint = reader.GetAttribute("hint", word) switch
            {
                null or "default" => OcsWordFontHint.Default,
                "eastAsia" => OcsWordFontHint.EastAsia,
                "cs" => OcsWordFontHint.ComplexScript,
                _ => throw Invalid("direct font hint")
            };
            var fonts = new OcsWordFonts(reader.GetAttribute("ascii", word), reader.GetAttribute("hAnsi", word),
                reader.GetAttribute("eastAsia", word), reader.GetAttribute("cs", word), hint);
            ValidateFonts(fonts);
            Leaf("ascii hAnsi eastAsia cs hint");
            return fonts;
        }
    }

    private void WriteFonts(XmlWriter xml, string prefix, OcsWordFonts fonts)
    {
        xml.WriteStartElement(prefix, "rFonts", word);
        if (fonts.Ascii is { } ascii)
            xml.WriteAttributeString("ascii", word, ascii);
        if (fonts.HighAnsi is { } highAnsi)
            xml.WriteAttributeString("hAnsi", word, highAnsi);
        if (fonts.EastAsia is { } eastAsia)
            xml.WriteAttributeString("eastAsia", word, eastAsia);
        if (fonts.ComplexScript is { } complexScript)
            xml.WriteAttributeString("cs", word, complexScript);
        switch (fonts.Hint)
        {
            case OcsWordFontHint.EastAsia:
                xml.WriteAttributeString("hint", word, "eastAsia");
                break;
            case OcsWordFontHint.ComplexScript:
                xml.WriteAttributeString("hint", word, "cs");
                break;
        }
        xml.WriteEndElement();
    }
}
