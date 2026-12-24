using System.Globalization;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookVisuals
{
    private static void AddRule(WorkbookPart book, S.Worksheet sheet, CellRange range, BrowserWorkbookEdit edit)
    {
        var groups = sheet.Elements<S.ConditionalFormatting>().ToArray();
        if (groups.Length >= BrowserConditionalFormatting.MaxRules ||
            groups.Sum(group => group.Elements<S.ConditionalFormattingRule>().Count()) >= BrowserConditionalFormatting.MaxRules)
            throw new InvalidDataException("This sheet has reached the conditional formatting rule limit.");

        var priority = 0;
        foreach (var existing in sheet.Descendants().Where(node => node.LocalName == "cfRule"))
        {
            var raw = RulePriorityAttribute(existing);
            if (raw is null)
                continue;
            if (!int.TryParse(raw, NumberStyles.None, CultureInfo.InvariantCulture, out var value) || value <= 0 || value == int.MaxValue)
                throw new InvalidDataException("An existing conditional formatting rule has an invalid priority.");
            priority = Math.Max(priority, value);
        }

        var rgb = edit.Color is { } color ? RuleRgb(color) : null;
        var rule = new S.ConditionalFormattingRule { Priority = priority + 1 };
        switch (edit.Type)
        {
            case "comparison":
                rule.Type = S.ConditionalFormatValues.CellIs;
                rule.Operator = edit.Operator switch
                {
                    "greaterThan" => S.ConditionalFormattingOperatorValues.GreaterThan,
                    "lessThan" => S.ConditionalFormattingOperatorValues.LessThan,
                    "equal" => S.ConditionalFormattingOperatorValues.Equal,
                    _ => throw new InvalidDataException("This conditional formatting comparison is not supported.")
                };
                if (edit.Value is not { } threshold || !double.IsFinite(threshold) || rgb is null)
                    throw new InvalidDataException("A comparison needs a finite threshold and a fill color.");
                rule.Append(new S.Formula(NumberText(threshold)));
                rule.FormatId = AddDifferentialFormat(book, new S.DifferentialFormat(DifferentialFill(rgb)));
                break;
            case "colorScale":
                CheckVisualRuleArea(groups, range, S.ConditionalFormatValues.ColorScale, BrowserConditionalFormatting.MaxColorScaleCells);
                rule.Type = S.ConditionalFormatValues.ColorScale;
                rule.Append(new S.ColorScale(
                    new S.ConditionalFormatValueObject { Type = S.ConditionalFormatValueObjectValues.Min },
                    new S.ConditionalFormatValueObject { Type = S.ConditionalFormatValueObjectValues.Max },
                    new S.Color { Rgb = "FFF8696B" }, new S.Color { Rgb = rgb ?? "FF63BE7B" }));
                break;
            case "dataBar":
                CheckVisualRuleArea(groups, range, S.ConditionalFormatValues.DataBar, BrowserConditionalFormatting.MaxDataBarCells);
                rule.Type = S.ConditionalFormatValues.DataBar;
                rule.Append(new S.DataBar(
                    new S.ConditionalFormatValueObject { Type = S.ConditionalFormatValueObjectValues.Min },
                    new S.ConditionalFormatValueObject { Type = S.ConditionalFormatValueObjectValues.Max },
                    new S.Color { Rgb = rgb ?? "FF638EC6" }));
                break;
            default:
                throw new InvalidDataException("This conditional formatting rule type is not supported.");
        }
        var formatting = new S.ConditionalFormatting(rule)
        {
            SequenceOfReferences = new ListValue<StringValue> { InnerText = range.ToString() }
        };
        if (groups.LastOrDefault() is { } last)
            last.InsertAfterSelf(formatting);
        else
            sheet.AddChild(formatting);
    }

    private static void CheckVisualRuleArea(S.ConditionalFormatting[] groups, CellRange pending,
        S.ConditionalFormatValues type, int limit, S.ConditionalFormattingRule? replacing = null)
    {
        var area = Area(pending);
        var typeName = new EnumValue<S.ConditionalFormatValues>(type).InnerText;
        foreach (var group in groups)
        {
            if (ParseGridRange(group.SequenceOfReferences?.InnerText) is { } range)
                area += Area(range) * group.Elements<S.ConditionalFormattingRule>().Count(rule =>
                    rule != replacing && rule.Type?.InnerText == typeName);
        }
        if (area > limit)
            throw BrowserWorkbook.InputError("This rule would exceed the browser's conditional formatting cell limit.");

        static int Area(CellRange range) => (range.End.Row - range.Start.Row + 1) * (range.End.Column - range.Start.Column + 1);
    }

    private static string RuleRgb(string? color) =>
        color is { Length: 7 } && color[0] == '#' && color[1..].All(Uri.IsHexDigit)
            ? "FF" + color[1..].ToUpperInvariant()
            : throw BrowserWorkbook.InputError("Expected a conditional formatting color of the form #RRGGBB.");

    private static S.Fill DifferentialFill(string rgb) => new(new S.PatternFill(
        new S.ForegroundColor { Rgb = rgb }, new S.BackgroundColor { Rgb = rgb }) { PatternType = S.PatternValues.Solid });

    private static string? RulePriorityAttribute(OpenXmlElement rule) =>
        rule.GetAttributes().FirstOrDefault(attribute => attribute.LocalName == "priority" && attribute.NamespaceUri == "").Value;

    private static uint AddDifferentialFormat(WorkbookPart book, S.DifferentialFormat format)
    {
        var part = book.WorkbookStylesPart;
        if (part is null)
        {
            part = book.AddNewPart<WorkbookStylesPart>();
            part.Stylesheet = BrowserWorkbook.CreateDefaultStylesheet();
        }
        var stylesheet = part.Stylesheet ?? throw new InvalidDataException("The workbook styles are missing.");
        var formats = stylesheet.DifferentialFormats;
        if (formats is null)
        {
            formats = new S.DifferentialFormats();
            stylesheet.AddChild(formats);
        }
        if (stylesheet.Elements<S.DifferentialFormats>().Skip(1).Any() ||
            formats.ChildElements.Any(child => child is not S.DifferentialFormat))
            throw BrowserWorkbook.InputError("This workbook has an unsupported conditional formatting style list.");
        var index = 0u;
        foreach (var existing in formats.Elements<S.DifferentialFormat>())
        {
            if (index >= BrowserConditionalFormatting.MaxDifferentialFormats)
                break;
            if (existing.OuterXml == format.OuterXml)
                return index;
            index++;
        }
        if (index >= BrowserConditionalFormatting.MaxDifferentialFormats)
            throw BrowserWorkbook.InputError("This workbook has reached the conditional formatting style limit.");
        formats.Append(format);
        formats.Count = index + 1;
        return index;
    }

    private static void ClearRules(S.Worksheet sheet, CellRange selection)
    {
        var remove = new List<S.ConditionalFormatting>();
        foreach (var group in sheet.Descendants().Where(node => node.LocalName == "conditionalFormatting"))
        {
            var references = group is S.ConditionalFormatting standard
                ? standard.SequenceOfReferences?.InnerText
                : group.ChildElements.Where(node => node.LocalName == "sqref").Take(2).ToArray() is [var reference]
                    ? reference.InnerText : null;
            if (string.IsNullOrWhiteSpace(references))
                throw new InvalidDataException("An existing conditional formatting group has no cell references.");

            var overlaps = false;
            var covered = true;
            foreach (var text in references.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries))
            {
                var range = BrowserWorkbook.ParseRange(text) ??
                    throw new InvalidDataException("An existing conditional formatting group has an invalid range.");
                overlaps |= ExcelPlainTable.Intersects(selection, range);
                covered &= selection.Contains(range.Start) && selection.Contains(range.End);
            }
            if (!overlaps)
                continue;
            if (group is not S.ConditionalFormatting formatting || formatting.Parent != sheet ||
                formatting.Pivot?.Value == true || formatting.Descendants<S.ExtensionList>().Any())
                throw new InvalidDataException("The selection contains conditional formatting this editor cannot safely clear.");
            if (!covered)
                throw new InvalidDataException("Select the full range of each conditional formatting rule to clear it.");
            remove.Add(formatting);
        }
        foreach (var group in remove)
            group.Remove();
    }
}
