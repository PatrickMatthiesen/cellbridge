using System.Globalization;
using System.Text;

namespace CellBridge.Lists.AspNetCore;

internal static class XmlDisplayText
{
    internal static void AppendDecoded(StringBuilder output, string text)
    {
        for (var index = 0; index < text.Length; index++)
        {
            if (text[index] == '_' && index + 6 < text.Length && text[index + 1] == 'x' && text[index + 6] == '_' &&
                ushort.TryParse(text.AsSpan(index + 2, 4), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var unit))
            {
                output.Append((char)unit);
                index += 6;
            }
            else output.Append(text[index]);
        }
    }

    // Escape XML-invalid UTF-16 units and literal escape sequences without
    // changing canonical schema names or record text. SpreadsheetML readers
    // decode this form; OData metadata consumers see its literal display text.
    internal static string Encode(string text)
    {
        StringBuilder? output = null;
        var start = 0;
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            var escapePrefix = c == '_' && i + 6 < text.Length && text[i + 1] == 'x' && text[i + 6] == '_' &&
                text.AsSpan(i + 2, 4).IndexOfAnyExcept("0123456789abcdefABCDEF") < 0;
            if (!escapePrefix)
            {
                if (c is '\t' or '\n' or '\r' || c >= 0x20 && c is not '\ufffe' and not '\uffff' && !char.IsSurrogate(c)) continue;
                if (char.IsHighSurrogate(c) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1])) { i++; continue; }
            }
            output ??= new StringBuilder(text.Length);
            output.Append(text, start, i - start);
            output.Append(CultureInfo.InvariantCulture, $"_x{(int)c:X4}_");
            start = i + 1;
        }
        return output is null ? text : output.Append(text, start, text.Length - start).ToString();
    }
}
