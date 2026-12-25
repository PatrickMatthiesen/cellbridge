using System.Globalization;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml;
using AxisShift = CellBridge.Editors.AspNetCore.BrowserWorkbookStructure.AxisShift;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookVisuals
{
    internal static void ShiftRules(S.Worksheet sheet, AxisShift? shift)
    {
        foreach (var group in sheet.Elements<S.ConditionalFormatting>().ToArray())
        {
            if (group.Pivot?.Value == true || group.MCAttributes is not null || group.ExtendedAttributes.Any() ||
                group.SequenceOfReferences?.Items is not { Count: > 0 } references ||
                !group.HasChildren || group.ChildElements.Any(child => child is not S.ConditionalFormattingRule rule ||
                    !IsValueRule(rule)))
                throw UnsupportedVisual("conditional formatting with unsupported dependencies");

            var moved = new List<string>(references.Count);
            var changed = false;
            foreach (var reference in references)
            {
                if (!ExcelPlainTable.TryRange(reference.Value, out var range))
                    throw UnsupportedVisual("conditional formatting with invalid ranges");
                var mapped = shift is { } axis ? axis.Map(range) : range;
                changed |= mapped != range;
                if (mapped is { } remaining)
                    moved.Add(mapped == range ? reference.Value! : remaining.ToString());
            }

            if (moved.Count == 0)
                group.Remove();
            else if (changed)
                group.SequenceOfReferences = new ListValue<StringValue> { InnerText = string.Join(' ', moved) };
        }
    }

    private static bool IsValueRule(S.ConditionalFormattingRule rule)
    {
        if (rule.MCAttributes is not null || rule.ExtendedAttributes.Any() ||
            rule.Descendants().Any(child => child.MCAttributes is not null || child.ExtendedAttributes.Any()))
            return false;

        if (rule.Type?.Value == S.ConditionalFormatValues.CellIs)
        {
            var count = rule.Operator?.InnerText switch
            {
                "between" or "notBetween" => 2,
                "equal" or "notEqual" or "lessThan" or "lessThanOrEqual" or "greaterThan" or "greaterThanOrEqual" => 1,
                _ => 0
            };
            return count > 0 && rule.ChildElements.Count == count &&
                rule.ChildElements.All(child => child is S.Formula formula && IsLiteral(formula.Text));
        }

        return rule.ChildElements.ToArray() switch
        {
            [S.ColorScale scale] when rule.Type?.Value == S.ConditionalFormatValues.ColorScale =>
                scale.ChildElements.ToArray() is [S.ConditionalFormatValueObject min, S.ConditionalFormatValueObject max,
                    S.Color, S.Color] && IsMinMax(min, max),
            [S.DataBar bar] when rule.Type?.Value == S.ConditionalFormatValues.DataBar =>
                bar.ChildElements.ToArray() is [S.ConditionalFormatValueObject min, S.ConditionalFormatValueObject max,
                    S.Color] && IsMinMax(min, max),
            _ => false
        };

        static bool IsLiteral(string text)
        {
            var literal = text.AsSpan().Trim();
            if (literal.Length > ExcelFormula.MaxLength)
                return false;
            if (literal.StartsWith("="))
                literal = literal[1..];
            if (literal is ['"', .., '"'])
                return !literal[1..^1].ToString().Replace("\"\"", "", StringComparison.Ordinal).Contains('"');
            return double.TryParse(literal, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) &&
                double.IsFinite(number);
        }

        static bool IsMinMax(S.ConditionalFormatValueObject min, S.ConditionalFormatValueObject max) =>
            min.Type?.Value == S.ConditionalFormatValueObjectValues.Min && min.Val is null && !min.HasChildren &&
            max.Type?.Value == S.ConditionalFormatValueObjectValues.Max && max.Val is null && !max.HasChildren;
    }

    private static bool SameChartMarkup(XElement actual, XElement expected)
    {
        var attributes = actual.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration);
        if (actual.Name != expected.Name ||
            attributes.Count() != expected.Attributes().Count(attribute => !attribute.IsNamespaceDeclaration) ||
            attributes.Any(attribute => expected.Attribute(attribute.Name)?.Value != attribute.Value))
            return false;

        using var nodes = ChartNodes(actual).GetEnumerator();
        foreach (var expectedNode in ChartNodes(expected))
        {
            if (!nodes.MoveNext())
                return false;
            var actualNode = nodes.Current;
            if (expectedNode is XElement expectedChild
                ? actualNode is not XElement actualChild || !SameChartMarkup(actualChild, expectedChild)
                : !XNode.DeepEquals(actualNode, expectedNode))
                return false;
        }
        return !nodes.MoveNext();
    }

    private static IEnumerable<XNode> ChartNodes(XElement element) =>
        element.Nodes().Where(node => !element.HasElements || node is not XText text ||
            !string.IsNullOrWhiteSpace(text.Value));

    private static InvalidDataException UnsupportedVisual(string feature) =>
        new($"Open this workbook in Excel to edit {feature} safely.");
}
