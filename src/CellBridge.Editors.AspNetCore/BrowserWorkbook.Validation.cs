using CellBridge.Client.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbook
{
    private const int MaxValidationCells = 10_000;

    internal static IEnumerable<CellRange> RequireValidationEditRanges(ExcelPackage workbook, uint sheetId, bool targetsOnly = false)
    {
        var worksheet = workbook.Sheet(sheetId);
        if ((worksheet.HasDataValidations && PlainWorksheet(workbook, sheetId).PlainEditingReadOnly) ||
            ReadValidationEditRanges(workbook, targetsOnly ? sheetId : null) is not { } ranges)
            throw InputError("Open this workbook in Excel to edit cells with unsupported data validation or dropdown sources.");
        return ranges[sheetId];
    }

    internal static ILookup<uint, CellRange>? ReadValidationEditRanges(ExcelPackage workbook, uint? targetsOnly = null)
    {
        var ranges = new List<(uint Sheet, CellRange Range)>();
        // A named dropdown can refer to values on a different worksheet, including a hidden one.
        IEnumerable<uint> sheets = targetsOnly is { } target ? [target] : workbook.Worksheets().Select(sheet => sheet.SheetId);
        foreach (var sheetId in sheets)
        {
            var worksheet = workbook.Sheet(sheetId);
            var root = workbook.LoadedWorksheetRoot(sheetId)!;
            // Extension and compatibility markup can carry rules outside the standard validation container.
            if (root.Elements().Any(element => (element.Name == ExcelPackage.S + "extLst" ||
                    element.Name.Namespace != ExcelPackage.S) && element.DescendantsAndSelf().Any(node =>
                        node.Name.LocalName is "dataValidations" or "dataValidation")))
                return null;
            if (!worksheet.HasDataValidations)
                continue;
            if (ExcelPlainValidation.Read(workbook, root, workbook.SheetPath(sheetId)) is not { } rules)
                return null;
            foreach (var rule in rules)
            {
                foreach (var range in rule.Ranges)
                    ranges.Add((sheetId, range));
                if (targetsOnly is null && rule.SourceSheet is { } sourceSheet && rule.SourceRange is { } sourceRange)
                    ranges.Add((sourceSheet, sourceRange));
            }
        }
        return ranges.ToLookup(entry => entry.Sheet, entry => entry.Range);
    }

    internal static void RejectValidationOverlap(IEnumerable<CellRange> validations, CellRange range)
    {
        if (validations.Any(validation => ExcelPlainTable.Intersects(range, validation)))
            throw InputError("Choose cells outside data validation ranges and dropdown sources.");
    }

    internal static bool CanEditValidationRule(ExcelWorksheet worksheet, ExcelPlainValidation rule, CellRange grid) =>
        worksheet.CanEditValidations && rule.Ranges is [var range] && grid.Contains(range.Start) &&
        grid.Contains(range.End) && WithinValidationCellLimit(range) &&
        worksheet.FirstUneditableValidationCell(range, MaxValidationCells) is null;

    private static bool WithinValidationCellLimit(CellRange range) =>
        (long)(range.End.Row - range.Start.Row + 1) * (range.End.Column - range.Start.Column + 1) <= MaxValidationCells;

    private static void EditValidation(ExcelPackage workbook, uint sheetId, WorksheetPart sheet, BrowserWorkbookEdit edit)
    {
        var dropdown = edit.Kind is "setDropdown" or "removeDropdown";
        var remove = edit.Kind is "removeDropdown" or "removeValidation";
        var label = dropdown ? "dropdown" : "validation rule";
        if (!ExcelPlainTable.TryRange(edit.Range, out var range) || !Grid.Contains(range.End))
            throw InputError($"Choose one rectangular range in {Grid} for the {label}.");

        var worksheet = PlainWorksheet(workbook, sheetId);
        const string unsupported = "Open this worksheet in Excel to change its data validation.";
        if (!(dropdown ? worksheet.CanEditDropdowns : worksheet.CanEditValidations) || sheet.Worksheet is not { } nativeSheet)
            throw InputError(unsupported);

        var rules = worksheet.PlainValidations;
        var container = nativeSheet.GetFirstChild<DataValidations>();
        var nativeRules = container?.Elements<DataValidation>().ToArray() ?? [];
        if (nativeRules.Length != rules.Length)
            throw InputError(unsupported);

        DataValidation? existing = null;
        ExcelPlainValidation? existingRule = null;
        for (var index = 0; index < rules.Length; index++)
        {
            var rule = rules[index];
            if (!rule.Ranges.Any(other => ExcelPlainTable.Intersects(range, other)))
                continue;
            if (rule.Ranges is not [var target] || target != range || dropdown && !rule.LiteralList)
                throw InputError(dropdown
                    ? "The selection overlaps existing data validation. Select the exact range of a single literal dropdown."
                    : "The selection overlaps existing data validation. Select the exact range of an individual rule.");
            existing = nativeRules[index];
            existingRule = rule;
        }

        if (remove && existing is null)
            throw InputError($"Select the exact range of the {label} to remove.");
        if (!remove || !dropdown)
        {
            if (!WithinValidationCellLimit(range))
                throw InputError($"Choose up to {MaxValidationCells} cells for the {label}.");
            if (worksheet.FirstUneditableValidationCell(range, MaxValidationCells) is { } blocked)
                throw InputError($"Cell {blocked} requires Excel. Choose a range of editable values.");
        }
        if (remove)
        {
            existing!.Remove();
            if (nativeRules.Length == 1)
                container!.Remove();
            else
                container!.Count = (uint)(nativeRules.Length - 1);
            return;
        }

        if (existing is null && (rules.Length >= ExcelPlainValidation.MaxRules ||
            rules.Sum(rule => rule.Ranges.Length) >= ExcelPlainValidation.MaxRanges))
            throw InputError("This worksheet has reached the browser's data validation limit.");

        var request = dropdown ? new BrowserValidationEdit("list", true, Choices: ReadDropdownChoices(edit.Name))
            : edit.Validation ?? throw InputError("Specify the validation rule.");
        var (proposed, formula1) = ReadValidationEdit(workbook, sheetId, range, request);
        foreach (var address in range.Enumerate(MaxValidationCells))
            if (!proposed.Accepts(worksheet.Value(address)))
                throw InputError(dropdown
                    ? $"Cell {address} already contains a value outside the dropdown options."
                    : $"Cell {address} already contains a value that does not satisfy the validation rule.");

        if (existing is null)
        {
            if (container is null)
            {
                container = new DataValidations();
                nativeSheet.AddChild(container);
            }
            existing = new DataValidation
            {
                SequenceOfReferences = new ListValue<StringValue> { InnerText = range.ToString() },
                ShowErrorMessage = true,
                ErrorStyle = DataValidationErrorStyleValues.Stop
            };
            container.Append(existing);
            container.Count = (uint)(nativeRules.Length + 1);
        }

        // Update the original element to preserve its prompt and error settings.
        var numeric = proposed.Numeric;
        if (numeric is null)
            existing.Type = DataValidationValues.List;
        else
        {
            existing.Type = numeric.IsDecimal ? DataValidationValues.Decimal : DataValidationValues.Whole;
            existing.ShowDropDown = null;
        }
        existing.Operator = numeric is null ? null
            : new EnumValue<DataValidationOperatorValues>(new DataValidationOperatorValues(numeric.Operator));
        if (proposed.SourceName is null || !string.Equals(proposed.SourceName, existingRule?.SourceName, StringComparison.OrdinalIgnoreCase))
            existing.Formula1 = new Formula1(formula1);
        existing.Formula2 = numeric?.Formula2 is { } formula2 ? new Formula2(formula2) : null;
        existing.AllowBlank = proposed.AllowBlank;
        if (dropdown)
        {
            existing.ShowDropDown = false;
            existing.ShowErrorMessage = true;
            existing.ErrorStyle = DataValidationErrorStyleValues.Stop;
            existing.Error ??= DropdownValueError;
        }
    }

    private static (ExcelPlainValidation Rule, string Formula1) ReadValidationEdit(ExcelPackage workbook, uint sheetId,
        CellRange range, BrowserValidationEdit edit)
    {
        if (edit.Type is "whole" or "decimal")
        {
            if (edit.Choices is not null || edit.SourceName is not null ||
                ExcelPlainValidation.ReadNumeric(edit.Type == "decimal", edit.Operator, edit.Formula1, edit.Formula2) is not { } numeric)
                throw InputError("Choose a numeric operator and enter its numeric bounds in ascending order for a two-bound rule.");
            return (new([range], edit.AllowBlank, null, Numeric: numeric), numeric.Formula1);
        }

        if (edit.Type != "list" || edit.Operator is not null || edit.Formula1 is not null || edit.Formula2 is not null ||
            (edit.Choices is null) == (edit.SourceName is null))
            throw InputError("Choose a list with literal options or an existing named range, or choose a numeric validation rule.");
        if (edit.Choices is { } choices)
            return (new([range], edit.AllowBlank, choices), WriteDropdownFormula(choices));

        var name = edit.SourceName!;
        if (!ExcelPlainValidation.TryReadNamedChoices(workbook, workbook.SheetPath(sheetId), name,
                out var sourceSheet, out var sourceRange, out var namedChoices))
            throw InputError("Choose an existing named row or column of text values.");
        if (sourceSheet == sheetId && ExcelPlainTable.Intersects(range, sourceRange))
            throw InputError("Choose a named range outside the cells it validates.");
        return (new([range], edit.AllowBlank, namedChoices, SourceSheet: sourceSheet,
            SourceRange: sourceRange, SourceName: name), name);
    }
}
