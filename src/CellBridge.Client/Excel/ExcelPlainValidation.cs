using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using static CellBridge.Client.Excel.ExcelPackage;

namespace CellBridge.Client.Excel;

internal sealed record ExcelPlainValidation(CellRange[] Ranges, bool AllowBlank, string[]? Choices,
    long? Minimum, long? Maximum, string? Prompt, string? Error, uint? SourceSheet = null, CellRange? SourceRange = null)
{
    private const int MaxRules = 64;
    private const int MaxRanges = 128;
    private const int MaxChoices = 256;
    private const long MaxInteger = 999_999_999_999_999;
    private static readonly Regex DefinedName = new(@"\A[A-Za-z_\\][A-Za-z0-9_.\\]{0,254}\z", RegexOptions.NonBacktracking);
    private static readonly Regex AbsoluteRange = new(@"\A\$[A-Za-z]{1,3}\$[1-9][0-9]{0,6}(?::\$[A-Za-z]{1,3}\$[1-9][0-9]{0,6})?\z",
        RegexOptions.NonBacktracking);

    internal bool Accepts(ExcelCellValue value) => value.Type == ExcelCellType.Blank ? AllowBlank
        : Choices is not null ? value.Type == ExcelCellType.String && Choices.Contains(value.RawValue, StringComparer.Ordinal)
        : value.Type == ExcelCellType.Number &&
          double.TryParse(value.RawValue, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) &&
          number == Math.Truncate(number) && number >= Minimum && number <= Maximum;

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
            switch ((string?)rule.Attribute("type"))
            {
                case "list" when formulas.Length == 1 && !hideDropDown && rule.Attribute("operator") is null:
                    if (!TryReadChoices(package, part, formulas[0].Value, out var sheetId, out var source, out var choices))
                        return null;
                    validations.Add(new(parsedTargets, allowBlank, choices, null, null, prompt, error, sheetId, source));
                    break;
                case "whole" when formulas.Length == 2 && formulas[1].Name == S + "formula2" &&
                                  (string?)rule.Attribute("operator") is null or "between":
                    if (!TryInteger(formulas[0].Value, out var minimum) ||
                        !TryInteger(formulas[1].Value, out var maximum) || minimum > maximum)
                        return null;
                    validations.Add(new(parsedTargets, allowBlank, null, minimum, maximum, prompt, error));
                    break;
                default:
                    return null;
            }
        }
        package.Charge(128L * (rules.Length + ranges.Count));
        return validations.ToArray();
    }

    private static bool TryReadChoices(ExcelPackage package, string part, string formula,
        out uint sheetId, out CellRange range, out string[] choices)
    {
        sheetId = 0;
        range = default;
        choices = [];
        if (formula.Length > 256)
            return false;
        var name = formula.Trim();
        if (name.StartsWith('='))
            name = name[1..];
        if (!DefinedName.IsMatch(name) || package.PlainValidationName(part, name) is not { } reference)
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

    private static bool TryInteger(string text, out long number) =>
        long.TryParse(text, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out number) &&
        number >= -MaxInteger && number <= MaxInteger;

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
