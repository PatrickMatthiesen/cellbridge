using System.Text;

namespace CellBridge.Client.Excel;

internal static partial class ExcelFormula
{
    private const string FutureFunctionPrefix = "_xlfn.";
    private const string XlookupName = "XLOOKUP";
    private const string TextJoinName = "TEXTJOIN";

    internal static string FormatFutureFunctionCalls(string formula, bool persist)
    {
        if (persist
            ? !formula.Contains(XlookupName, StringComparison.OrdinalIgnoreCase) &&
                !formula.Contains(TextJoinName, StringComparison.OrdinalIgnoreCase)
            : !formula.Contains(FutureFunctionPrefix, StringComparison.OrdinalIgnoreCase))
            return formula;

        StringBuilder? result = null;
        var copied = 0;
        try
        {
            var previous = default(Token);
            foreach (var token in Tokens(formula))
            {
                if (token.Kind == TokenKind.Symbol && formula[token.Start] == '(' && previous.Kind == TokenKind.Name)
                {
                    var name = formula.AsSpan(previous.Start, previous.End - previous.Start);
                    var prefixed = name.StartsWith(FutureFunctionPrefix, StringComparison.OrdinalIgnoreCase);
                    var localName = prefixed ? name[FutureFunctionPrefix.Length..] : name;
                    var supported = localName.Equals(XlookupName, StringComparison.OrdinalIgnoreCase) ||
                        localName.Equals(TextJoinName, StringComparison.OrdinalIgnoreCase);
                    var rewrite = supported && (persist
                        ? !name.StartsWith(FutureFunctionPrefix, StringComparison.Ordinal)
                        : prefixed);
                    if (rewrite)
                    {
                        result ??= new StringBuilder(formula.Length);
                        result.Append(formula, copied, previous.Start - copied);
                        if (persist)
                            result.Append(FutureFunctionPrefix);
                        copied = previous.Start + (prefixed ? FutureFunctionPrefix.Length : 0);
                    }
                }
                previous = token;
            }
        }
        catch (ArgumentException)
        {
            // Leave malformed structured references for the caller's formula validator.
            return formula;
        }
        return result?.Append(formula, copied, formula.Length - copied).ToString() ?? formula;
    }
}
