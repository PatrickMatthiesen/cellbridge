using System.Text;

namespace CellBridge.Client.Excel;

internal static partial class ExcelFormula
{
    private const string FutureFunctionPrefix = "_xlfn.";
    private const string XlookupName = "XLOOKUP";
    private const string StoredXlookupName = FutureFunctionPrefix + XlookupName;

    internal static string FormatXlookupCalls(string formula, bool persist)
    {
        if (!formula.Contains(persist ? XlookupName : StoredXlookupName, StringComparison.OrdinalIgnoreCase))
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
                    var prefixed = name.Equals(StoredXlookupName, StringComparison.OrdinalIgnoreCase);
                    var rewrite = persist
                        ? name.Equals(XlookupName, StringComparison.OrdinalIgnoreCase) ||
                            prefixed && !name.StartsWith(FutureFunctionPrefix, StringComparison.Ordinal)
                        : prefixed;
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
