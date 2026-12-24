using System.Globalization;
using System.Xml.Linq;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserConditionalFormatting
{
    private static Dictionary<uint, int> RulePriorities(XElement sheet, XElement[] source)
    {
        var counts = source.Select(rule => Unsigned(rule.Attribute("priority")))
            .Where(priority => priority is > 0 and < int.MaxValue).Distinct().ToDictionary(priority => priority, _ => 0);
        foreach (var rule in sheet.Elements().Where(child => child.Name != S + "sheetData").DescendantsAndSelf())
        {
            if (rule.Name.LocalName != "cfRule")
                continue;
            var priority = NativePriority((string?)rule.Attribute("priority"));
            if (counts.TryGetValue(priority, out var count))
                counts[priority] = count + 1;
        }
        return counts;
    }

    internal static uint NativePriority(string? value) =>
        uint.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var priority) ? priority : 0;

    private static bool CanEditRule(XElement rule) =>
        rule.Parent is { } group &&
        HasOnlyAttributes(group, "sqref", "pivot") &&
        (string?)group.Attribute("pivot") is null or "0" or "false" &&
        HasOnlyElementContent(group) && group.Elements().All(child => child.Name == S + "cfRule") &&
        HasOnlyAttributes(rule, "type", "priority", "stopIfTrue", "operator", "dxfId") &&
        HasOnlyElementContent(rule) &&
        (string?)rule.Attribute("stopIfTrue") is null or "0" or "false" or "1" or "true";

    private static bool CanEditVisualRule(XElement rule, XElement visual) =>
        rule.Attribute("operator") is null && rule.Attribute("dxfId") is null &&
        HasOnlyElementContent(visual) &&
        HasOnlyAttributes(visual, visual.Name == S + "dataBar" ? ["minLength", "maxLength", "showValue"] : []) &&
        visual.Elements().All(child => child.Name == S + "cfvo"
            ? HasOnlyAttributes(child, "type", "val", "gte") && HasNoContent(child) &&
                (string?)child.Attribute("gte") is null or "1" or "true"
            : IsEditableColor(child));

    private static bool CanEditStyle(XElement style, BrowserWorkbookFormats formats)
    {
        if (!HasOnlyAttributes(style) || !HasOnlyChildren(style, "font", "fill"))
            return false;
        var font = style.Element(S + "font");
        if (font is not null && (!HasOnlyAttributes(font) || !HasOnlyChildren(font, "b", "i", "color") ||
            font.Elements().Any(child => child.Name == S + "color"
                ? !IsEditableColor(child) || formats.ReadColor(child) is null
                : !HasOnlyAttributes(child, "val") || !HasNoContent(child) || FontFlag(child) is null)))
            return false;
        if (style.Element(S + "fill") is not { } fill)
            return true;
        if (!HasOnlyAttributes(fill) || !HasOnlyChildren(fill, "patternFill") ||
            fill.Element(S + "patternFill") is not { } pattern || !HasOnlyAttributes(pattern, "patternType") ||
            !HasOnlyChildren(pattern, "fgColor", "bgColor") ||
            (string?)pattern.Attribute("patternType") is not (null or "solid") ||
            pattern.Attribute("patternType") is null && pattern.Element(S + "fgColor") is not null)
            return false;
        return ReadFill(fill, formats) is not null &&
            pattern.Elements().All(color => IsEditableColor(color) && formats.ReadColor(color) is not null);
    }

    private static bool IsEditableColor(XElement color) =>
        HasNoContent(color) && HasOnlyAttributes(color, "rgb", "theme", "indexed", "tint") &&
        color.Attributes().Count(attribute => attribute.Name.LocalName is "rgb" or "theme" or "indexed") == 1 &&
        (color.Attribute("tint") is null || ReadNumber((string?)color.Attribute("tint")) is >= -1 and <= 1);

    private static bool HasNoContent(XElement element) =>
        element.Nodes().All(node => node is XText text && string.IsNullOrWhiteSpace(text.Value));

    private static bool HasOnlyElementContent(XElement element) =>
        element.Nodes().All(node => node is XElement || node is XText text && string.IsNullOrWhiteSpace(text.Value));

    private static bool HasOnlyAttributes(XElement element, params string[] names) =>
        element.Attributes().All(attribute => attribute.IsNamespaceDeclaration ||
            attribute.Name.NamespaceName.Length == 0 && names.Contains(attribute.Name.LocalName));

    private static bool HasOnlyChildren(XElement element, params string[] names) =>
        HasOnlyElementContent(element) &&
        element.Elements().All(child => child.Name.Namespace == S && names.Contains(child.Name.LocalName)) &&
        names.All(name => !element.Elements(S + name).Skip(1).Any());
}
