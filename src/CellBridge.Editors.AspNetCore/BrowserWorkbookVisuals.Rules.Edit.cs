using System.Xml;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookVisuals
{
    private static void EditRule(ExcelPackage workbook, uint sheetId, WorkbookPart book, S.Worksheet sheet,
        BrowserWorkbookEdit edit)
    {
        var options = edit.Rule ?? throw BrowserWorkbook.InputError("Choose a conditional formatting rule.");
        var grid = BrowserWorkbook.Grid;
        var rules = BrowserConditionalFormatting.Read(workbook, sheetId, grid, new BrowserWorkbookFormats(workbook)) ?? [];
        if (rules.FirstOrDefault(rule => rule.Priority == options.Id && rule.Editable) is not { } current)
            throw BrowserWorkbook.InputError("Choose a conditional formatting rule that can be edited in the browser.");
        var groups = sheet.Elements<S.ConditionalFormatting>().ToArray();
        var rule = groups.SelectMany(group => group.Elements<S.ConditionalFormattingRule>())
            .Single(candidate => ReadRulePriority(candidate) == options.Id);
        var owner = (S.ConditionalFormatting)rule.Parent!;

        if (edit.Kind == "removeRule")
        {
            if (options != new BrowserConditionalEdit(options.Id) || !string.IsNullOrEmpty(edit.Range))
                throw BrowserWorkbook.InputError("Choose one conditional formatting rule to delete.");
            rule.Remove();
            if (!owner.Elements<S.ConditionalFormattingRule>().Any())
                owner.Remove();
            return;
        }

        var oldRange = new CellRange(new(current.Range.StartRow, current.Range.StartColumn),
            new(current.Range.EndRow, current.Range.EndColumn));
        var range = string.IsNullOrEmpty(edit.Range) ? oldRange : ParseGridRange(edit.Range) ??
            throw BrowserWorkbook.InputError("Enter one range inside the editable grid.");
        var moved = range != oldRange;
        var hasStyleEdit = options.Color is not null || options.Fill is not null || options.Bold is not null || options.Italic is not null;
        if (options.Text is not null && current.Text is null ||
            options.Comparison is not null && current.Comparison is null ||
            options.ColorScale is not null && current.ColorScale is null ||
            options.DataBar is not null && current.DataBar is null ||
            hasStyleEdit && current.Text is null && current.Comparison is null)
            throw BrowserWorkbook.InputError("Choose settings that apply to this conditional formatting rule.");

        if (current.ColorScale is { } scale)
        {
            if (moved)
                CheckVisualRuleArea(groups, range, S.ConditionalFormatValues.ColorScale, BrowserConditionalFormatting.MaxColorScaleCells, rule);
            if (options.ColorScale is { } updatedScale)
                EditColorScale(rule.GetFirstChild<S.ColorScale>()!, scale, updatedScale);
        }
        else if (current.DataBar is { } bar)
        {
            if (moved)
                CheckVisualRuleArea(groups, range, S.ConditionalFormatValues.DataBar, BrowserConditionalFormatting.MaxDataBarCells, rule);
            if (options.DataBar is { } updatedBar)
                EditDataBar(rule.GetFirstChild<S.DataBar>()!, bar, updatedBar);
        }
        else
        {
            if (options.Comparison is { } comparison && comparison != current.Comparison)
                EditComparison(rule, comparison);
            if (current.Text is { } text && (options.Text is not null && options.Text != text ||
                moved && rule.Type?.Value == S.ConditionalFormatValues.Expression))
                EditTextComparison(rule, range, options.Text ?? text);
            if (hasStyleEdit)
                EditRuleStyle(book, rule, current, options);
        }

        if (options.StopIfTrue is { } stop && stop != current.StopIfTrue)
            rule.StopIfTrue = stop ? new BooleanValue(true) : null;
        if (options.Priority is { } priority && priority != current.Priority)
            MoveRulePriority(sheet, rule, current.Priority, priority, rules);
        if (moved)
        {
            var references = new ListValue<StringValue> { InnerText = range.ToString() };
            if (!owner.Elements<S.ConditionalFormattingRule>().Skip(1).Any())
                owner.SequenceOfReferences = references;
            else
            {
                var split = (S.ConditionalFormatting)owner.CloneNode(false);
                split.SequenceOfReferences = references;
                rule.Remove();
                split.Append(rule);
                owner.InsertAfterSelf(split);
            }
        }
    }

    private static void EditComparison(S.ConditionalFormattingRule rule, BrowserConditionalComparison comparison)
    {
        var operands = BrowserConditionalFormatting.ComparisonArity(comparison.Operator);
        if (operands == 0 || !double.IsFinite(comparison.First) ||
            (operands == 2 ? comparison.Second is not { } second || !double.IsFinite(second) : comparison.Second is not null))
            throw BrowserWorkbook.InputError("Choose a comparison with the required finite numbers.");
        rule.Operator = comparison.Operator switch
        {
            "equal" => S.ConditionalFormattingOperatorValues.Equal,
            "notEqual" => S.ConditionalFormattingOperatorValues.NotEqual,
            "lessThan" => S.ConditionalFormattingOperatorValues.LessThan,
            "lessThanOrEqual" => S.ConditionalFormattingOperatorValues.LessThanOrEqual,
            "greaterThan" => S.ConditionalFormattingOperatorValues.GreaterThan,
            "greaterThanOrEqual" => S.ConditionalFormattingOperatorValues.GreaterThanOrEqual,
            "between" => S.ConditionalFormattingOperatorValues.Between,
            "notBetween" => S.ConditionalFormattingOperatorValues.NotBetween,
            _ => throw BrowserWorkbook.InputError("Choose a supported comparison.")
        };
        rule.RemoveAllChildren<S.Formula>();
        rule.Append(new S.Formula(NumberText(comparison.First)));
        if (comparison.Second is { } end)
            rule.Append(new S.Formula(NumberText(end)));
    }

    private static void EditTextComparison(S.ConditionalFormattingRule rule, CellRange range, string text)
    {
        if (text.Length is 0 or > BrowserConditionalFormatting.MaxTextFormulaLength)
            throw BrowserWorkbook.InputError("Enter a nonempty text comparison that fits in the rule formula.");
        var literal = "\"" + text.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"";
        var formula = rule.Type?.Value == S.ConditionalFormatValues.Expression ? $"{range.Start}={literal}" : literal;
        if (formula.Length > BrowserConditionalFormatting.MaxTextFormulaLength)
            throw BrowserWorkbook.InputError("Enter a shorter text comparison.");
        try
        {
            XmlConvert.VerifyXmlChars(formula);
        }
        catch (XmlException)
        {
            throw BrowserWorkbook.InputError("The text comparison contains a character that Excel cannot store.");
        }
        rule.GetFirstChild<S.Formula>()!.Text = formula;
    }

    private static uint ReadRulePriority(OpenXmlElement rule) =>
        BrowserConditionalFormatting.NativePriority(RulePriorityAttribute(rule));

    private static void MoveRulePriority(S.Worksheet sheet, S.ConditionalFormattingRule rule, uint original,
        uint requested, BrowserConditionalFormat[] rules)
    {
        if (requested is 0 or >= int.MaxValue)
            throw BrowserWorkbook.InputError("Enter a positive conditional formatting priority below 2147483647.");
        var first = Math.Min(original, requested);
        var last = Math.Max(original, requested);
        var affected = sheet.ChildElements.Where(child => child is not S.SheetData).SelectMany(child => child.Descendants())
            .Where(other => other != rule && other.LocalName == "cfRule")
            .Select(other => (Rule: other, Priority: ReadRulePriority(other)))
            .Where(other => other.Priority >= first && other.Priority <= last).ToArray();
        var editable = rules.Where(other => other.Editable).Select(other => other.Priority).ToHashSet();
        if (affected.Any(other => other.Rule is not S.ConditionalFormattingRule || !editable.Contains(other.Priority)))
            throw BrowserWorkbook.InputError("This priority would change a rule that must be edited in Excel.");
        var shift = requested < original ? 1 : -1;
        foreach (var other in affected)
            ((S.ConditionalFormattingRule)other.Rule).Priority = (int)other.Priority + shift;
        rule.Priority = (int)requested;
    }
}
