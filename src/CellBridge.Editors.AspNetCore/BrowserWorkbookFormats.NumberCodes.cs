using System.Text.RegularExpressions;
using System.Xml;

namespace CellBridge.Editors.AspNetCore;

internal sealed partial class BrowserWorkbookFormats
{
    private const int MaxNumberCodeLength = 64;

    private static bool IsEditableNumberCode(string? code)
    {
        if (code is not { Length: > 0 and <= MaxNumberCodeLength } || code.Any(char.IsControl))
            return false;
        try
        {
            XmlConvert.VerifyXmlChars(code);
        }
        catch (XmlException)
        {
            return false;
        }

        if (code is "mmm" or "dd mmm yyyy" || NumericSection().IsMatch(code))
            return true;

        // Match the browser formatter. A single section can include a quoted semicolon.
        var sections = code.Split(';', 4);
        if (sections.Length is < 2 or > 3)
            return false;
        var negative = sections[1];
        if (negative.StartsWith("[Red]", StringComparison.OrdinalIgnoreCase))
            negative = negative[5..];
        if (negative.Length >= 2 && negative[0] == '(' && negative[^1] == ')')
            negative = negative[1..^1];
        return NumericSection().IsMatch(sections[0]) && NumericSection().IsMatch(negative) &&
            (sections.Length == 2 || NumericSection().IsMatch(sections[2]));
    }

    [GeneratedRegex("""\A(?:#,##)?0(?:\.0{1,8})?(?:%|"[^"]{0,32}")?\z""", RegexOptions.CultureInvariant)]
    private static partial Regex NumericSection();

    private uint ResolveExactNumberCode(uint originalId, string code) =>
        Existing.NumberFormatCode(originalId) == code ? originalId : AddOrReuseNumberFormat(code, exact: true);
}
