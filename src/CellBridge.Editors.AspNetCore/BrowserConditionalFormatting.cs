using System.Globalization;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserConditionalFormat(
    BrowserReadOnlyRange Range, uint Priority,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool StopIfTrue = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Text = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Color = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Fill = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] bool? Bold = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] bool? Italic = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserConditionalDataBar? DataBar = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserConditionalComparison? Comparison = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserConditionalColorScale? ColorScale = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool Editable = false);

[JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
internal sealed record BrowserConditionalEdit(uint Id, uint? Priority = null, bool? StopIfTrue = null,
    string? Text = null, BrowserConditionalComparison? Comparison = null,
    string? Color = null, string? Fill = null, bool? Bold = null, bool? Italic = null,
    BrowserConditionalColorScale? ColorScale = null, BrowserConditionalDataBar? DataBar = null);

internal sealed record BrowserConditionalDataBar(string Color,
    [property: JsonRequired] int MinLength, [property: JsonRequired] int MaxLength);

internal sealed record BrowserConditionalComparison(string Operator, [property: JsonRequired] double First,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] double? Second = null);

internal sealed record BrowserConditionalColorScale(BrowserConditionalColorStop Minimum, BrowserConditionalColorStop Maximum,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserConditionalColorStop? Midpoint = null);

internal sealed record BrowserConditionalColorStop(string Kind, string Color,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] double? Value = null);

internal static partial class BrowserConditionalFormatting
{
    internal const int MaxRules = 64;
    internal const int MaxDifferentialFormats = 256;
    internal const int MaxDataBarCells = 4096;
    internal const int MaxColorScaleCells = 4096;
    internal const int MaxTextFormulaLength = 512;

    [GeneratedRegex("""\A\s*=?\s*(?<cell>\$?[A-Za-z]{1,3}\$?[0-9]{1,7})\s*=\s*"(?<text>(?:[^"]|"")+)"\s*\z""",
        RegexOptions.NonBacktracking)]
    private static partial Regex SameCellExpression();

    [GeneratedRegex("""\A\s*=?\s*"(?<text>(?:[^"]|"")+)"\s*\z""", RegexOptions.NonBacktracking)]
    private static partial Regex TextLiteral();

    internal static BrowserConditionalFormat[]? Read(ExcelPackage workbook, uint sheetId, CellRange grid,
        BrowserWorkbookFormats formats)
    {
        if (workbook.LoadedWorksheetRoot(sheetId) is not { } sheet)
            return null;
        var groups = sheet.Elements(S + "conditionalFormatting").Take(MaxRules + 1).ToArray();
        if (groups is not { Length: > 0 and <= MaxRules })
            return null;
        var source = groups.SelectMany(group => group.Elements(S + "cfRule")).Take(MaxRules + 1).ToArray();
        if (source.Length > MaxRules)
            return null;

        var dxfs = workbook.StylesRoot?.Element(S + "dxfs")?.Elements(S + "dxf")
            .Take(MaxDifferentialFormats).ToArray() ?? [];
        var canEdit = sheet.Element(S + "sheetProtection") is null && sheet.Element(S + "protectedRanges") is null &&
            !workbook.BlocksPlainEdits();
        var priorities = canEdit ? RulePriorities(sheet, source) : null;
        var rules = new List<BrowserConditionalFormat>();
        var remainingBarCells = MaxDataBarCells;
        var remainingScaleCells = MaxColorScaleCells;
        foreach (var (rule, priority) in source.Select(rule => (rule, Priority: Unsigned(rule.Attribute("priority"))))
                     .Where(pair => pair.Priority is > 0 and < uint.MaxValue).OrderBy(pair => pair.Priority))
        {
            if (ParseRange((string?)rule.Parent?.Attribute("sqref")) is not { } range ||
                range.End.Row < grid.Start.Row || range.End.Column < grid.Start.Column ||
                range.Start.Row > grid.End.Row || range.Start.Column > grid.End.Column)
                continue;
            var display = new BrowserReadOnlyRange(Math.Max(range.Start.Row, grid.Start.Row), Math.Max(range.Start.Column, grid.Start.Column),
                Math.Min(range.End.Row, grid.End.Row), Math.Min(range.End.Column, grid.End.Column));
            var stop = (string?)rule.Attribute("stopIfTrue") is "1" or "true";
            var children = rule.Elements().Take(3).ToArray();
            var type = (string?)rule.Attribute("type");
            var editable = priority < int.MaxValue && priorities?.GetValueOrDefault(priority) == 1 &&
                grid.Contains(range.Start) && grid.Contains(range.End) && CanEditRule(rule);
            if (type is "dataBar" or "colorScale")
            {
                var area = (long)(range.End.Row - range.Start.Row + 1) * (range.End.Column - range.Start.Column + 1);
                if (children.Length != 1 || !grid.Contains(range.Start) || !grid.Contains(range.End))
                    continue;
                if (type == "dataBar" && area <= remainingBarCells && ReadDataBar(children[0], formats) is { } dataBar)
                {
                    remainingBarCells -= (int)area;
                    rules.Add(new(display, priority, stop, DataBar: dataBar,
                        Editable: editable && CanEditVisualRule(rule, children[0])));
                }
                if (type == "colorScale" && area <= remainingScaleCells && ReadColorScale(children[0], formats) is { } scale)
                {
                    remainingScaleCells -= (int)area;
                    rules.Add(new(display, priority, stop, ColorScale: scale,
                        Editable: editable && CanEditVisualRule(rule, children[0])));
                }
                continue;
            }
            if (children.Length is < 1 or > 2 || ReadFormula(children[0]) is not { } first)
                continue;

            var operation = (string?)rule.Attribute("operator");
            var text = children.Length == 1 ? ReadText(type, operation, first, range) : null;
            var comparison = type == "cellIs" ? ReadComparison(operation, first, children) : null;
            if (text is null && comparison is null)
                continue;

            var id = Unsigned(rule.Attribute("dxfId"));
            var dxf = id < dxfs.Length ? dxfs[id] : null;
            var font = dxf?.Element(S + "font");
            var color = formats.ReadColor(font?.Element(S + "color"));
            var fill = ReadFill(dxf?.Element(S + "fill"), formats);
            var bold = FontFlag(font?.Element(S + "b"));
            var italic = FontFlag(font?.Element(S + "i"));
            editable &= (type != "expression" || rule.Attribute("operator") is null) &&
                children.All(formula => HasOnlyAttributes(formula)) &&
                (rule.Attribute("dxfId") is null || dxf is not null && CanEditStyle(dxf, formats));
            if (stop || color is not null || fill is not null || bold is not null || italic is not null || editable)
            {
                rules.Add(new(display, priority, stop, text, color, fill, bold, italic, Comparison: comparison,
                    Editable: editable));
            }
        }

        if (rules.Count == 0)
            return null;
        workbook.Charge(rules.Sum(rule => 256L + (rule.Text?.Length ?? 0) * 2L + (rule.ColorScale is null ? 0 : 256L)));
        return rules.ToArray();
    }

    private static string? ReadFormula(XElement formula) =>
        formula.Name == S + "formula" && formula.FirstNode is XText text && text.NextNode is null ? text.Value : null;

    private static BrowserConditionalComparison? ReadComparison(string? operation, string first, XElement[] formulas)
    {
        var required = ComparisonArity(operation);
        if (formulas.Length != required || ReadNumber(first, formula: true) is not { } threshold)
            return null;
        if (required == 1)
            return new(operation!, threshold);

        return ReadNumber(ReadFormula(formulas[1]), formula: true) is { } second
            ? new(operation!, threshold, second) : null;
    }

    internal static int ComparisonArity(string? operation) => operation switch
    {
        "equal" or "notEqual" or "lessThan" or "lessThanOrEqual" or "greaterThan" or "greaterThanOrEqual" => 1,
        "between" or "notBetween" => 2,
        _ => 0
    };

    private static double? ReadNumber(string? text, bool formula = false)
    {
        if (text is not { Length: > 0 and <= 128 })
            return null;
        var literal = text.AsSpan().Trim();
        if (formula && literal.StartsWith("="))
            literal = literal[1..];
        return double.TryParse(literal, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && double.IsFinite(value)
            ? value : null;
    }

    private static CellRange? ParseRange(string? text) =>
        text is { Length: > 0 and <= 32 } ? BrowserWorkbook.ParseRange(text.Trim()) : null;

    private static string? ReadText(string? type, string? operation, string formula, CellRange range)
    {
        if (formula.Length > MaxTextFormulaLength)
            return null;
        var match = type switch
        {
            "expression" => SameCellExpression().Match(formula),
            "cellIs" when operation == "equal" => TextLiteral().Match(formula),
            _ => Match.Empty
        };
        if (!match.Success)
            return null;
        if (type == "expression")
        {
            var reference = match.Groups["cell"].Value;
            if (ParseRange(reference)?.Start != range.Start ||
                reference.StartsWith('$') && range.Start.Column != range.End.Column ||
                reference.IndexOf('$', 1) >= 0 && range.Start.Row != range.End.Row)
                return null;
        }
        return match.Groups["text"].Value.Replace("\"\"", "\"", StringComparison.Ordinal);
    }

    private static BrowserConditionalDataBar? ReadDataBar(XElement bar, BrowserWorkbookFormats formats)
    {
        if (bar.Name != S + "dataBar" || (string?)bar.Attribute("showValue") is not (null or "1" or "true"))
            return null;
        var min = Unsigned(bar.Attribute("minLength"), 10);
        var max = Unsigned(bar.Attribute("maxLength"), 90);
        var children = bar.Elements().Take(4).ToArray();
        if (min > max || max > 100 || children.Length != 3 ||
            children[0].Name != S + "cfvo" || (string?)children[0].Attribute("type") != "min" ||
            children[1].Name != S + "cfvo" || (string?)children[1].Attribute("type") != "max" ||
            children[2].Name != S + "color" || formats.ReadColor(children[2]) is not { } color)
            return null;
        return new(color, (int)min, (int)max);
    }

    private static BrowserConditionalColorScale? ReadColorScale(XElement scale, BrowserWorkbookFormats formats)
    {
        if (scale.Name != S + "colorScale")
            return null;
        var children = scale.Elements().Take(7).ToArray();
        if (children.Length is not (4 or 6))
            return null;

        var count = children.Length / 2;
        var stops = new BrowserConditionalColorStop[count];
        for (var index = 0; index < count; index++)
        {
            var threshold = children[index];
            var color = children[index + count];
            if (threshold.Name != S + "cfvo" || threshold.HasElements || color.Name != S + "color" ||
                formats.ReadColor(color) is not { } rgb)
                return null;
            var kind = (string?)threshold.Attribute("type");
            var value = ReadNumber((string?)threshold.Attribute("val"));
            if (!ValidColorStop(kind, value, index, count))
                return null;
            stops[index] = new(kind!, rgb, kind is "min" or "max" ? null : value);
        }
        return new(stops[0], stops[^1], count == 3 ? stops[1] : null);
    }

    internal static bool ValidColorStop(string? kind, double? value, int index, int count) => kind switch
    {
        "min" => index == 0,
        "max" => index == count - 1,
        "num" => value is { } number && double.IsFinite(number),
        "percentile" => index == 1 && count == 3 && value is >= 0 and <= 100,
        _ => false
    };

    private static string? ReadFill(XElement? fill, BrowserWorkbookFormats formats)
    {
        var pattern = fill?.Element(S + "patternFill");
        return (string?)pattern?.Attribute("patternType") switch
        {
            null => formats.ReadColor(pattern?.Element(S + "bgColor")),
            "solid" => formats.ReadColor(pattern?.Element(S + "fgColor") ?? pattern?.Element(S + "bgColor")),
            _ => null
        };
    }

    private static bool? FontFlag(XElement? element) => (string?)element?.Attribute("val") switch
    {
        null => element is null ? null : true,
        "1" or "true" => true,
        "0" or "false" => false,
        _ => null
    };

    private static uint Unsigned(XAttribute? attribute, uint fallback = uint.MaxValue) => attribute is null
        ? fallback : uint.TryParse(attribute.Value, NumberStyles.None, CultureInfo.InvariantCulture, out var value)
            ? value : uint.MaxValue;
}
