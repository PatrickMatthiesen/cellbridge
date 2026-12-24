namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserFormula
{
    // Use the parser to distinguish names from function calls, sheet and table labels, and literals.
    internal static int? CountRangeNameReferences(string text, string name)
    {
        if (text.Length is 0 or > MaxImportedStoredFormulaLength)
            return null;
        try
        {
            return Count(new Parser(DisplayFormula(text), maxExpressions: MaxImportedExpressions).Parse(), name);
        }
        catch (InvalidFormulaException)
        {
            return null;
        }

        static int Count(Expression expression, string name) => expression switch
        {
            Name reference => string.Equals(reference.Text, name, StringComparison.OrdinalIgnoreCase) ? 1 : 0,
            Unary unary => Count(unary.Operand, name),
            Binary binary => Count(binary.Left, name) + Count(binary.Right, name),
            Call call => call.Arguments.Sum(argument => Count(argument, name)),
            _ => 0
        };
    }
}
