using System.Collections.Frozen;
using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using System.Xml;
using CellBridge.Client;
using CellBridge.Client.Excel;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserSheet(string Name, BrowserCell[] Cells, bool ReadOnly,
    BrowserReadOnlyRange[] ReadOnlyRanges, bool Date1904,
    IReadOnlyDictionary<int, BrowserCellFormat> RowFormats, IReadOnlyDictionary<int, BrowserCellFormat> ColumnFormats,
    BrowserSheetLayout Layout,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserWorkbookChart[]? Charts = null);
internal readonly record struct BrowserReadOnlyRange(int StartRow, int StartColumn, int EndRow, int EndColumn);
internal sealed record BrowserCell(string Address, string Value, string? Formula, bool ReadOnly, bool Calculated = false,
    string? RawType = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserCellFormat? Format = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? ResultType = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] uint? AppearanceId = null);
internal sealed record BrowserChange(string Sheet, string Address, string Value, bool Formula = false,
    BrowserCellFormat? Format = null, bool FormatOnly = false);

internal static partial class BrowserWorkbook
{
    private const int MaxColumns = 128;
    private const int MaxRows = 10_000;
    private const int MaxChanges = 1_000;
    private const int MaxSheets = 128;
    private const int MaxRestrictedRanges = 512;
    internal static readonly CellRange Grid = new(new CellAddress(1, 1), new CellAddress(MaxRows, MaxColumns));
    private static readonly BrowserCellFormat GeneralFormat = new();
    private static readonly IReadOnlyDictionary<int, BrowserCellFormat> NoFormats =
        FrozenDictionary<int, BrowserCellFormat>.Empty;
    private static readonly BrowserSheetLayout PreviewLayout = new(null, null, true,
        FrozenDictionary<int, double>.Empty, FrozenDictionary<int, double>.Empty, [], null,
        FrozenDictionary<uint, BrowserCellAppearance>.Empty, FrozenDictionary<int, uint>.Empty, FrozenDictionary<int, uint>.Empty);
    internal static readonly ExcelWorkbookLimits Limits = new()
    {
        MaxPackageBytes = 32 * 1024 * 1024,
        MaxPartBytes = 8 * 1024 * 1024,
        MaxExpandedBytes = 64 * 1024 * 1024,
        MaxEntries = 2_048,
        MaxXmlDepth = 64
    };
    private static readonly Regex ExcelNumber = new(
        @"^[+-]?(?:0|[1-9][0-9]*)(?:\.[0-9]*)?(?:[eE][+-]?[0-9]+)?$|^[+-]?\.[0-9]+(?:[eE][+-]?[0-9]+)?$",
        RegexOptions.NonBacktracking);
    private static readonly string[] RawTypes =
        Array.ConvertAll(Enum.GetNames<ExcelCellType>(), JsonNamingPolicy.CamelCase.ConvertName);

    public static BrowserSheet[] Read(Stream input, BrowserMergeScope? scope = null) =>
        WithWorkbook(input, workbook => Project(workbook, new(workbook, new()), scope),
            projectSavedPackage: true);

    internal static BrowserSheet[] Preview(Stream input, BrowserChange[] changes) =>
        WithWorkbook(input, workbook =>
        {
            var calculator = new BrowserFormula.WorkbookCalculator(workbook, new());
            ApplyChanges(workbook, calculator, changes, persist: false, out var valuesChanged);
            return Project(workbook, calculator, scope: null, preview: true, valuesChanged: valuesChanged);
        });

    private static BrowserSheet[] Project(ExcelPackage workbook,
        BrowserFormula.WorkbookCalculator calculator, BrowserMergeScope? scope, bool preview = false, bool valuesChanged = false)
    {
        var workbookReadOnly = workbook.BlocksPlainEdits();
        // A short shared string reference can expand to thousands of characters per cell in JSON.
        var remainingCharacters = 4 * 1024 * 1024;
        var remainingCells = 100_000;
        var includeCache = !valuesChanged && !workbook.CalculationIncomplete;
        var formats = preview ? null : new BrowserWorkbookFormats(workbook);
        var visible = workbook.VisibleWorksheets(MaxSheets);
        IReadOnlyDictionary<string, BrowserWorkbookChart[]>? charts = null;
        var sheets = new BrowserSheet[visible.Count];
        for (var sheetIndex = 0; sheetIndex < visible.Count; sheetIndex++)
        {
            var sheet = visible[sheetIndex];
            var worksheet = calculator.GetWorksheet(sheet.SheetId);
            var readOnly = workbookReadOnly || worksheet.PlainEditingReadOnly;
            var appearances = preview ? null : new Dictionary<uint, BrowserCellAppearance>();
            uint? AppearanceId(uint style)
            {
                if (formats?.ReadAppearance(style) is not { } appearance)
                    return null;
                if (appearances!.TryAdd(style, appearance))
                    workbook.Charge(320);
                return style;
            }
            AppearanceId(0);
            var cells = new List<BrowserCell>();
            foreach (var gridCell in worksheet.GridCells(Grid))
            {
                var address = gridCell.Address;
                var cell = gridCell.ReadValue(ignoreCalculatedResult: valuesChanged);
                var isFormula = cell.Type == ExcelCellType.Formula;
                var (supported, result) = isFormula ? calculator.Calculate(sheet.SheetId, address, cell.RawValue) : default;
                var formula = isFormula && cell.RawValue is { Length: > 0 } text
                    ? (text.StartsWith('=') ? "" : "=") + (supported ? BrowserFormula.DisplayFormula(text) : text)
                    : null;
                var calculated = false;
                var value = cell.RawValue;
                if (isFormula)
                {
                    calculated = result is not null;
                    value = BrowserFormula.Display(result);
                    if (!calculated && !supported && includeCache)
                    {
                        result = gridCell.FormulaCache;
                        value = result?.RawValue;
                    }
                }
                else if (!includeCache && !valuesChanged && worksheet.IsCalculatedCell(address))
                    value = null;
                var characters = (value?.Length ?? 0) + (formula?.Length ?? 0);
                remainingCharacters -= characters;
                if (--remainingCells < 0 || remainingCharacters < 0)
                    throw new InvalidDataException("This workbook has too much data for the browser grid.");
                workbook.Charge(128L + characters * 2L);
                var resultType = result?.Type switch
                {
                    null => null,
                    ExcelCellType.String => "text",
                    var type => RawTypes[(int)type]
                };
                var style = gridCell.Style;
                var appearance = style == 0 ? null : AppearanceId(style);
                cells.Add(new BrowserCell(gridCell.Reference, value ?? "", formula,
                    readOnly || !gridCell.IsEditable(style, supported), calculated,
                    RawTypes[(int)cell.Type], formats?.Read(style), resultType, appearance));
            }

            if (worksheet.HasDrawing)
                charts ??= BrowserWorkbookCharts.Read(workbook);
            var sheetCharts = charts?.GetValueOrDefault(sheet.Name);
            if (formats is null)
            {
                // The preview endpoint returns calculated cells and charts. Chart refresh also uses scalar cells.
                sheets[sheetIndex] = new BrowserSheet(sheet.Name, cells.ToArray(), readOnly, [], workbook.Date1904,
                    NoFormats, NoFormats, PreviewLayout, sheetCharts);
                continue;
            }

            BrowserReadOnlyRange[] ranges = readOnly ? [] : worksheet.PlainReadOnlyRanges(Grid).Select(range =>
            {
                workbook.Charge(128);
                return new BrowserReadOnlyRange(range.Start.Row, range.Start.Column, range.End.Row, range.End.Column);
            }).ToArray();
            var rowFormats = new Dictionary<int, BrowserCellFormat>();
            var rowAppearances = new Dictionary<int, uint>();
            foreach (var (index, style) in worksheet.PlainRowStyles(Grid.End.Row))
            {
                rowFormats.Add(index, formats.Read(style) ?? GeneralFormat);
                rowAppearances.Add(index, AppearanceId(style) ?? 0);
            }
            var columnFormats = new Dictionary<int, BrowserCellFormat>();
            var columnAppearances = new Dictionary<int, uint>();
            for (var column = Grid.Start.Column; column <= Grid.End.Column; column++)
            {
                var style = worksheet.PlainColumnStyle(column);
                if (formats.Read(style) is { } format)
                    columnFormats.Add(column, format);
                if (style != 0 && AppearanceId(style) is { } appearance)
                    columnAppearances.Add(column, appearance);
            }
            workbook.Charge(64L * (rowFormats.Count + columnFormats.Count));
            var layout = BrowserSheetLayout.Read(worksheet, Grid, formats, appearances!, rowAppearances, columnAppearances,
                readOnly, workbook, sheet.SheetId);
            workbook.Charge(64L * (layout.RowHeights.Count + layout.ColumnWidths.Count + layout.Merges.Length));
            sheets[sheetIndex] = new BrowserSheet(sheet.Name, cells.ToArray(), readOnly, ranges, workbook.Date1904,
                rowFormats, columnFormats, layout, sheetCharts);
        }

        if (scope is not null)
        {
            scope.Append(workbook.Date1904 ? 1u : 0u);
            foreach (var sheet in workbook.ListSheets())
            {
                var id = sheet.SheetId;
                var isVisible = visible.Contains(sheet);
                scope.Append(id);
                scope.Append(sheet.Name);
                scope.Append(workbook.SheetPath(id));
                scope.Append(isVisible ? 1u : 0u);
                // Visible parts are already loaded for the grid. Their revision UID can distinguish reused sheet IDs.
                scope.Append(isVisible ? workbook.SheetUid(id) : null);
            }
            foreach (var sheet in visible)
            {
                if (calculator.GetWorksheet(sheet.SheetId).StructureRevision is not { } revision)
                    continue;
                scope.Append("CellBridge worksheet structure revision");
                scope.Append(sheet.SheetId);
                scope.Append(revision);
            }
        }

        return BrowserWorkbookCharts.Refresh(sheets);
    }

    public static MemoryStream Apply(Stream input, BrowserChange[] changes) =>
        WithWorkbook(input, workbook =>
        {
            var calculator = new BrowserFormula.WorkbookCalculator(workbook, new());
            if (!ApplyChanges(workbook, calculator, changes, persist: true, out var valuesChanged))
                return workbook.UnchangedForEditor();
            if (valuesChanged)
                BrowserWorkbookCharts.RefreshCaches(workbook, calculator);
            return workbook.SaveForEditor();
        });

    private static bool ApplyChanges(ExcelPackage workbook, BrowserFormula.WorkbookCalculator calculator,
        BrowserChange[] changes, bool persist, out bool valuesChanged)
    {
        valuesChanged = false;
        var visible = workbook.VisibleWorksheets(MaxSheets).ToDictionary(sheet => sheet.Name, StringComparer.Ordinal);
        if (changes is null || changes.Length > MaxChanges)
            throw new InvalidDataException("Send at most 1,000 cell changes per save.");
        if (changes.Length == 0)
            return false;
        if (workbook.BlocksPlainEdits())
            throw new InvalidDataException("Open this protected, signed, or legacy shared workbook in Excel to edit it.");

        var edits = new Dictionary<uint, Dictionary<CellAddress, (ExcelCellValue? Value, BrowserCellFormat? Format)>>();
        var listSources = new HashSet<(uint Sheet, CellRange Range)>();
        var formats = new BrowserWorkbookFormats(workbook);
        foreach (var change in changes)
        {
            if (change?.Sheet is null || !visible.TryGetValue(change.Sheet, out var sheet))
                throw new InvalidDataException("Choose a visible worksheet before editing a cell.");

            var address = ParseAddress(change.Address);
            var format = formats.Validate(change.Format);
            var worksheet = calculator.GetWorksheet(sheet.SheetId);
            var allowOrdinaryFormula = worksheet.IsOrdinaryFormula(address) &&
                calculator.Supports(sheet.SheetId, address, worksheet.Value(address).RawValue);
            if (!worksheet.IsPlainCellEditable(address, allowOrdinaryFormula))
                throw new InvalidDataException($"Cell {address} requires Excel. Choose an editable cell.");

            var validation = worksheet.PlainValidation(address);
            var value = change.FormatOnly ? null : ParseValue(change.Value, change.Formula, validation?.Choices is not null);
            if (validation is not null)
            {
                if (format is not null || value is null || !validation.Accepts(value))
                    throw new InvalidDataException($"Cell {address}: {validation.Error ?? "Enter a value that satisfies the cell's validation."}");
                if (validation.SourceSheet is { } sourceSheet && validation.SourceRange is { } sourceRange)
                    listSources.Add((sourceSheet, sourceRange));
            }
            if (value?.Type == ExcelCellType.Formula)
            {
                if (!change.Value.StartsWith('=') || !calculator.Supports(sheet.SheetId, address, change.Value) ||
                    BrowserFormula.StoreTableSelectors(value.RawValue!) is not { } stored)
                {
                    var error = new FormulaEditException(change.Sheet, address);
                    throw new InvalidDataException(error.Message, error);
                }
                value = value with { RawValue = ExcelFormula.FormatXlookupCalls(stored, persist: true) };
            }

            if (!edits.TryGetValue(sheet.SheetId, out var sheetEdits))
                edits.Add(sheet.SheetId, sheetEdits = []);
            if (!sheetEdits.TryAdd(address, (value, format)))
                throw new InvalidDataException("Send each cell address once per save.");
            workbook.Charge(240L + (value?.RawValue?.Length ?? 0) * 8L);
        }

        foreach (var (sourceSheet, sourceRange) in listSources)
            if (edits.TryGetValue(sourceSheet, out var sourceEdits) &&
                sourceEdits.Any(edit => edit.Value.Value is not null && sourceRange.Contains(edit.Key)))
                throw new InvalidDataException("Save changes to the dropdown source separately before choosing a value.");

        var changed = false;
        foreach (var (sheetId, sheetEdits) in edits)
        {
            var worksheet = calculator.GetWorksheet(sheetId);
            var values = new Dictionary<CellAddress, ExcelCellValue>();
            var styles = new Dictionary<CellAddress, uint>();
            foreach (var (address, (value, format)) in sheetEdits)
            {
                if (value is not null)
                    values.Add(address, value);
                if (format is not null)
                {
                    var original = worksheet.StyleIndex(address);
                    var updated = formats.Patch(original, format);
                    if (original != updated)
                        styles.Add(address, updated);
                }
            }

            var changedCells = worksheet.Apply(values, persist);
            // Formula and chart previews use cell values and the original format metadata.
            // Still patch the stylesheet in memory to validate the edits and enforce style limits.
            if (persist && styles.Count > 0)
                worksheet.ApplyStyles(styles);
            if (styles.Count == 0 && changedCells.Count == 0)
                continue;

            if (persist)
            {
                workbook.MarkSheetChanged(sheetId);
                if (changedCells.Count > 0)
                    workbook.PruneCalculationChain(sheetId, changedCells);
            }
            valuesChanged |= changedCells.Count > 0;
            changed = true;
        }
        if (!changed || !persist)
            return changed;

        if (valuesChanged)
        {
            foreach (var sheet in workbook.ListSheets())
                if (workbook.IsWorksheet(sheet.SheetId) && PlainWorksheet(workbook, sheet.SheetId).InvalidateFormulaCaches())
                    workbook.MarkSheetChanged(sheet.SheetId);
            workbook.RequestRecalculation();
        }
        formats.Save();
        return true;
    }

    internal sealed class FormulaEditException(string sheet, CellAddress address) : Exception(
        $"Check the formula in {sheet}!{address}. Use supported functions, references in {Grid} on visible sheets, and commas between arguments.");

    private static ExcelWorksheet PlainWorksheet(ExcelPackage workbook, uint sheetId)
    {
        var worksheet = workbook.Sheet(sheetId);
        worksheet.ValidatePlainEditing(MaxColumns, MaxRestrictedRanges);
        return worksheet;
    }

    private static CellAddress ParseAddress(string? text)
    {
        if (text is { Length: >= 2 and <= 7 })
        {
            try
            {
                var address = CellAddress.Parse(text);
                if (Grid.Contains(address) && string.Equals(address.ToString(), text, StringComparison.OrdinalIgnoreCase))
                    return address;
            }
            catch (ArgumentException)
            {
                // Use the same error for every unsupported browser address.
            }
        }
        throw new InvalidDataException($"Choose a cell in {Grid}.");
    }

    private static ExcelCellValue ParseValue(string? value, bool formula, bool listChoice)
    {
        if (value is null || value.Length > 32_767)
            throw new InvalidDataException("Use text or a number up to 32,767 characters in each cell.");
        try
        {
            XmlConvert.VerifyXmlChars(value);
        }
        catch (XmlException)
        {
            throw new InvalidDataException("Remove unsupported control characters from the edited cell.");
        }

        if (formula)
            return ExcelCellValue.Formula(value);

        if (value.Length == 0)
            return ExcelCellValue.Blank;
        return !listChoice && TryExcelNumber(value, out var number) ? ExcelCellValue.Number(number) : ExcelCellValue.String(value);
    }

    private static bool TryExcelNumber(string value, out double number)
    {
        number = 0;
        if (value.Length > 32 || !ExcelNumber.IsMatch(value) ||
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

        return significantDigits <= 15 && (significantDigits == 0 || Math.Abs(number) >= 2.2250738585072014E-308);
    }

    private static T WithWorkbook<T>(Stream input, Func<ExcelPackage, T> action, bool projectSavedPackage = false)
    {
        try
        {
            var package = RawOfficeZip.EditorInput.Read(input, Limits.MaxPackageBytes,
                "The workbook exceeds the browser's file size limit.", projectSavedPackage);
            var budget = new PackageMemoryBudget(Limits.MaxSessionBytes);
            budget.Charge(package.Bytes.LongLength + package.BufferCapacity);
            using var workbook = new ExcelPackage(package, Limits, budget);
            return action(workbook);
        }
        catch (Exception error) when (error is IOException or XmlException or ArgumentException or
            InvalidOperationException or FormatException or OverflowException or NotSupportedException)
        {
            throw new InvalidDataException("Open a valid, unencrypted .xlsx workbook in the browser.", error);
        }
    }
}
