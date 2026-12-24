using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Client.Excel;

internal sealed record ExcelPlainValidation(CellRange[] Ranges, bool AllowBlank, string[]? Choices,
    string? Prompt = null, string? Error = null, uint? SourceSheet = null, CellRange? SourceRange = null,
    string? SourceName = null, ExcelNumericValidation? Numeric = null)
{
    internal const int MaxRules = 64;
    internal const int MaxRanges = 128;
    private const int MaxChoices = 256;
    private const long MaxInteger = 999_999_999_999_999;
    private static readonly Regex DefinedName = new(@"\A[A-Za-z_\\][A-Za-z0-9_.\\]{0,254}\z", RegexOptions.NonBacktracking);
    private static readonly Regex AbsoluteRange = new(@"\A\$[A-Za-z]{1,3}\$[1-9][0-9]{0,6}(?::\$[A-Za-z]{1,3}\$[1-9][0-9]{0,6})?\z",
        RegexOptions.NonBacktracking);
    private static readonly Regex QuotedList = new("\\A\"(?:\"\"|[^\"])*\"\\z", RegexOptions.NonBacktracking);
    private static readonly Regex ExcelNumber = new(
        @"\A[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?\z",
        RegexOptions.NonBacktracking);

    internal bool LiteralList => Choices is not null && SourceName is null;

    internal bool Accepts(ExcelCellValue value)
    {
        if (value.Type == ExcelCellType.Blank)
            return AllowBlank;
        if (value.Type == ExcelCellType.String)
            return Choices is not null && Choices.Contains(value.RawValue, StringComparer.Ordinal);
        if (value.Type != ExcelCellType.Number || value.RawValue is not { } raw ||
            !TryExcelNumber(raw, out var number, stored: true))
            return false;
        if (Choices is not null)
            return LiteralList && Choices.Any(choice => TryExcelNumber(choice, out var candidate) && number == candidate);
        return Numeric?.Accepts(number) == true;
    }

    internal static ExcelPlainValidation[]? Read(ExcelPackage package, XElement root, string part)
    {
        var containers = root.Elements(S + "dataValidations").Take(2).ToArray();
        if (containers.Length == 0)
            return [];
        if (containers.Length != 1)
            return null;

        var container = containers[0];
        var rules = container.Elements().Take(MaxRules + 1).ToArray();
        if (rules.Length is 0 or > MaxRules ||
            container.Attribute("count") is { } count &&
            (!int.TryParse(count.Value, NumberStyles.None, CultureInfo.InvariantCulture, out var declared) || declared != rules.Length) ||
            !TryBoolean(container, "disablePrompts", out var disablePrompts) ||
            container.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                (attribute.Name.Namespace != XNamespace.None || attribute.Name.LocalName is not
                    ("count" or "disablePrompts" or "xWindow" or "yWindow"))))
            return null;

        var validations = new List<ExcelPlainValidation>(rules.Length);
        var ranges = new List<CellRange>();
        foreach (var rule in rules)
        {
            if (rule.Name != S + "dataValidation" ||
                rule.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                    (attribute.Name.Namespace != XNamespace.None || attribute.Name.LocalName is not
                        ("type" or "operator" or "allowBlank" or "showDropDown" or "showInputMessage" or "showErrorMessage" or
                         "errorStyle" or "errorTitle" or "error" or "promptTitle" or "prompt" or "sqref"))) ||
                !TryBoolean(rule, "allowBlank", out var allowBlank) ||
                !TryBoolean(rule, "showDropDown", out var hideDropDown) ||
                !TryBoolean(rule, "showInputMessage", out var showPrompt) ||
                !TryBoolean(rule, "showErrorMessage", out _) ||
                (string?)rule.Attribute("errorStyle") is not (null or "stop" or "warning" or "information"))
                return null;

            var targets = ((string?)rule.Attribute("sqref"))?.Split([' ', '\t', '\r', '\n'], MaxRanges + 1,
                StringSplitOptions.RemoveEmptyEntries);
            if (targets is null || targets.Length == 0 || targets.Length + ranges.Count > MaxRanges)
                return null;
            var parsedTargets = new CellRange[targets.Length];
            for (var index = 0; index < targets.Length; index++)
            {
                if (!TryParseRange(targets[index], out var range) || ranges.Any(existing => Intersects(existing, range)))
                    return null;
                parsedTargets[index] = range;
                ranges.Add(range);
            }

            var formulas = rule.Elements().Take(3).ToArray();
            if (formulas.Length == 0 || formulas[0].Name != S + "formula1" ||
                formulas.Any(formula => formula.HasElements || formula.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration)))
                return null;
            var prompt = showPrompt && !disablePrompts ? Message(rule, "prompt", "promptTitle") : null;
            var error = Message(rule, "error", "errorTitle");
            var type = (string?)rule.Attribute("type");
            switch (type)
            {
                case "list" when formulas.Length == 1 && !hideDropDown && rule.Attribute("operator") is null:
                    var listFormula = formulas[0].Value;
                    if (ReadLiteralChoices(package, listFormula) is { } literalChoices)
                        validations.Add(new(parsedTargets, allowBlank, literalChoices, prompt, error));
                    else
                    {
                        if (listFormula.Length > 256)
                            return null;
                        var name = listFormula.Trim();
                        if (name.StartsWith('='))
                            name = name[1..];
                        if (!TryReadNamedChoices(package, part, name, out var sheetId, out var source, out var choices))
                            return null;
                        validations.Add(new(parsedTargets, allowBlank, choices, prompt, error, sheetId, source, name));
                    }
                    break;
                case "whole" or "decimal" when formulas.Length == 1 ||
                                                formulas.Length == 2 && formulas[1].Name == S + "formula2":
                    if (ReadNumeric(type == "decimal", (string?)rule.Attribute("operator"), formulas[0].Value,
                            formulas.Length == 2 ? formulas[1].Value : null) is not { } numeric)
                        return null;
                    validations.Add(new(parsedTargets, allowBlank, null, prompt, error, Numeric: numeric));
                    break;
                default:
                    return null;
            }
        }
        package.Charge(128L * (rules.Length + ranges.Count));
        return validations.ToArray();
    }

    private static string[]? ReadLiteralChoices(ExcelPackage package, string formula)
    {
        if (formula.Length > MaxChoices + 3)
            return null;
        if (formula.StartsWith('='))
            formula = formula[1..];
        if (!QuotedList.IsMatch(formula))
            return null;
        var choices = formula[1..^1].Replace("\"\"", "\"", StringComparison.Ordinal).Split(',');
        if (choices.Length > MaxChoices ||
            choices.Any(choice => choice.Length == 0 || choice.Length > MaxChoices || choice.Any(char.IsControl)))
            return null;
        foreach (var choice in choices)
            package.Charge(64L + choice.Length * 4L);
        return choices;
    }

    internal static bool TryReadNamedChoices(ExcelPackage package, string part, string name,
        out uint sheetId, out CellRange range, out string[] choices)
    {
        sheetId = 0;
        range = default;
        choices = [];
        if (name.Length > 255 || !DefinedName.IsMatch(name) || package.PlainValidationName(part, name) is not { } reference)
            return false;

        if (reference.StartsWith('='))
            reference = reference[1..];
        var separator = reference.LastIndexOf('!');
        if (separator <= 0 || !AbsoluteRange.IsMatch(reference[(separator + 1)..]) ||
            !TryParseRange(reference[(separator + 1)..], out range) ||
            range.Start.Row != range.End.Row && range.Start.Column != range.End.Column ||
            Math.Max(range.End.Row - range.Start.Row, range.End.Column - range.Start.Column) >= MaxChoices)
            return false;

        var sheetName = reference[..separator];
        if (sheetName.Length >= 2 && sheetName[0] == '\'' && sheetName[^1] == '\'')
            sheetName = sheetName[1..^1].Replace("''", "'", StringComparison.Ordinal);
        else if (sheetName.Any(character => !char.IsLetterOrDigit(character) && character is not ('_' or '.')))
            return false;
        if (sheetName.IndexOfAny(['[', ']', ':']) >= 0 || !package.TryPlainValidationSheet(sheetName, out sheetId))
            return false;
        var worksheet = package.Sheet(sheetId);
        var items = new List<string>();
        foreach (var address in range.Enumerate(MaxChoices))
        {
            var value = worksheet.Value(address);
            if (worksheet.IsCalculatedCell(address) || value.Type != ExcelCellType.String ||
                value.RawValue is not { Length: > 0 and <= 256 } item ||
                item.IndexOfAny(['\r', '\n', '\t']) >= 0)
                return false;
            package.Charge(64L + item.Length * 4L);
            items.Add(item);
        }
        choices = items.ToArray();
        return true;
    }

    private static bool TryParseRange(string text, out CellRange range)
    {
        range = default;
        if (text.Length is 0 or > 27)
            return false;
        try
        {
            range = CellRange.Parse(text);
            return true;
        }
        catch (ArgumentException)
        {
            return false;
        }
    }

    private static bool Intersects(CellRange left, CellRange right) =>
        left.Start.Row <= right.End.Row && right.Start.Row <= left.End.Row &&
        left.Start.Column <= right.End.Column && right.Start.Column <= left.End.Column;

    internal static ExcelNumericValidation? ReadNumeric(bool isDecimal, string? comparison, string? formula1, string? formula2)
    {
        comparison ??= "between";
        if (comparison is not ("between" or "notBetween" or "equal" or "notEqual" or "lessThan" or
            "lessThanOrEqual" or "greaterThan" or "greaterThanOrEqual") ||
            formula1 is null || !TryBound(formula1, isDecimal, out var first))
            return null;

        if (comparison is "between" or "notBetween")
            return formula2 is not null && TryBound(formula2, isDecimal, out var second) && first <= second
                ? new(isDecimal, comparison, formula1, formula2, first, second) : null;
        return formula2 is null ? new(isDecimal, comparison, formula1, null, first, null) : null;
    }

    private static bool TryBound(string text, bool isDecimal, out double number)
    {
        number = 0;
        if (text.Length is 0 or > 32 || text.EndsWith('\n') || text.Contains('\0'))
            return false;
        if (isDecimal)
            return TryExcelNumber(text, out number);
        var parsed = long.TryParse(text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var integer);
        number = integer;
        return parsed && integer >= -MaxInteger && integer <= MaxInteger;
    }

    internal static bool TryExcelNumber(string value, out double number, bool stored = false)
    {
        number = 0;
        if (value.Length > 32)
            return false;
        if (!stored)
        {
            // Preserve the existing inference rules for new input.
            if (value.EndsWith('\n'))
                value = value[..^1];
            var digits = value.AsSpan();
            if (digits.Length > 0 && digits[0] is '+' or '-')
                digits = digits[1..];
            if (digits is ['0', >= '0' and <= '9', ..])
                return false;
        }
        if (!ExcelNumber.IsMatch(value) ||
            !double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out number) ||
            !double.IsFinite(number) || Math.Abs(number) > 9.99999999999999E+307)
            return false;

        // Keep identifiers and values Excel cannot store without losing digits as text.
        var significantDigits = 0;
        foreach (var character in value)
        {
            if (character is 'e' or 'E')
                break;
            if (character is >= '1' and <= '9' || character == '0' && significantDigits > 0)
                significantDigits++;
        }

        return (stored || significantDigits <= 15) && (significantDigits == 0 || Math.Abs(number) >= 2.2250738585072014E-308);
    }

    private static bool TryBoolean(XElement rule, string name, out bool enabled)
    {
        var value = (string?)rule.Attribute(name);
        enabled = value is "1" or "true";
        return enabled || value is null or "0" or "false";
    }

    private static string? Message(XElement rule, string text, string title) =>
        (string?)rule.Attribute(text) is { Length: > 0 and <= 255 } message ? message :
        (string?)rule.Attribute(title) is { Length: > 0 and <= 32 } heading ? heading : null;
}

internal sealed record ExcelNumericValidation(bool IsDecimal, string Operator, string Formula1, string? Formula2,
    double First, double? Second)
{
    internal bool Accepts(double number) =>
        (IsDecimal || number == Math.Truncate(number)) && (Operator switch
        {
            "between" => number >= First && number <= Second,
            "notBetween" => number < First || number > Second,
            "equal" => number == First,
            "notEqual" => number != First,
            "lessThan" => number < First,
            "lessThanOrEqual" => number <= First,
            "greaterThan" => number > First,
            "greaterThanOrEqual" => number >= First,
            _ => false
        });
}
