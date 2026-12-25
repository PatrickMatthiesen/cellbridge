using System.Text;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbook
{
    private static bool CollectNamedRangeFormulaRewrites(WorkbookPart book, WorksheetPart part, Dictionary<string, int> formulas,
        string name, string replacement, List<(CellFormula Formula, string Text)> rewrites)
    {
        var matches = book.Workbook!.Sheets!.Elements<Sheet>().Where(entry => entry.Id?.Value is { } id &&
            book.TryGetPartById(id, out var related) && related == part).Take(2).ToArray();
        if (matches is not [var match] || match.State is { } state && state.Value != SheetStateValues.Visible ||
            part.Worksheet is not { } sheet || sheet.Elements<SheetData>().Take(2).ToArray() is not [var data] ||
            sheet.ChildElements.Any(child => child is SheetProtection or ProtectedRanges or CustomSheetViews or WorksheetExtensionList))
            return false;

        var growth = 0L;
        foreach (var formula in data.Elements<Row>().SelectMany(row => row.Elements<Cell>()).SelectMany(cell => cell.Elements<CellFormula>()))
        {
            if (!formulas.TryGetValue(formula.Text, out var remaining))
                continue;
            if (formula.Parent is not Cell cell || cell.CellMetaIndex is not null || cell.ValueMetaIndex is not null ||
                cell.Elements<CellFormula>().Skip(1).Any() || formula.MCAttributes is not null || formula.HasChildren ||
                formula.GetAttributes().Any(attribute => attribute.NamespaceUri.Length != 0 ||
                    attribute.LocalName != "t" || attribute.Value != "normal") ||
                RewriteNamedRangeFormula(formula.Text, name, replacement) is not { } updated)
                return false;

            if (remaining == 1)
                formulas.Remove(formula.Text);
            else
                formulas[formula.Text] = remaining - 1;
            growth += Math.Max(0, Encoding.UTF8.GetByteCount(updated) - Encoding.UTF8.GetByteCount(formula.Text));
            rewrites.Add((formula, updated));
        }

        // The stream scan must account for every matching formula in plain worksheet cells.
        return formulas.Count == 0 && (growth == 0 || Encoding.UTF8.GetByteCount(sheet.OuterXml) + growth <= Limits.MaxPartBytes);
    }

    private static string? RewriteNamedRangeFormula(string formula, string name, string replacement)
    {
        if (BrowserFormula.CountRangeNameReferences(formula, name) is not int expected || expected == 0)
            return null;
        var result = new StringBuilder(formula.Length);
        var copied = 0;
        var replaced = 0;
        foreach (var token in RangeNameTokens.EnumerateMatches(formula))
        {
            var following = formula.AsSpan(token.Index + token.Length).TrimStart();
            if (!formula.AsSpan(token.Index, token.Length).Equals(name, StringComparison.OrdinalIgnoreCase) ||
                following.StartsWith("!") || following.StartsWith("(") || following.StartsWith("["))
                continue;
            result.Append(formula, copied, token.Index - copied).Append(replacement);
            copied = token.Index + token.Length;
            replaced++;
        }

        if (replaced != expected)
            return null;
        var rewritten = result.Append(formula.AsSpan(copied)).ToString();
        if (BrowserFormula.CountRangeNameReferences(rewritten, replacement) != replaced)
            return null;
        try
        {
            ExcelFormula.Validate(rewritten);
            return rewritten;
        }
        catch (ArgumentException)
        {
            return null;
        }
    }
}
