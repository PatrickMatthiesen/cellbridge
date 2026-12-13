using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using System.Xml;
using CellBridge.Client.Excel;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserSheet(string Name, BrowserCell[] Cells, bool ReadOnly,
    BrowserReadOnlyRange[] ReadOnlyRanges, bool Date1904,
    IReadOnlyDictionary<int, BrowserCellFormat> RowFormats, IReadOnlyDictionary<int, BrowserCellFormat> ColumnFormats);
internal readonly record struct BrowserReadOnlyRange(int StartRow, int StartColumn, int EndRow, int EndColumn);
internal sealed record BrowserCell(string Address, string Value, string? Formula, bool ReadOnly, bool Calculated = false,
    string? RawType = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserCellFormat? Format = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? ResultType = null);
internal sealed record BrowserChange(string Sheet, string Address, string Value, bool Formula = false,
    BrowserCellFormat? Format = null, bool FormatOnly = false);

internal static class BrowserWorkbook
{
    private const int MaxColumns = 52;
    private const int MaxChanges = 1_000;
    private const int MaxSheets = 128;
    private const int MaxRestrictedRanges = 512;
    internal static readonly CellRange Grid = new(new CellAddress(1, 1), new CellAddress(500, MaxColumns));
    private static readonly BrowserCellFormat GeneralFormat = new();
    private static readonly ExcelWorkbookLimits Limits = new()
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

    public static BrowserSheet[] Read(Stream input, BrowserMergeScope? scope = null) => WithWorkbook(input, (_, workbook) =>
    {
        var workbookReadOnly = workbook.BlocksPlainEdits();
        // A short shared string reference can expand to thousands of characters per cell in JSON.
        var remainingCharacters = 4 * 1024 * 1024;
        var remainingCells = 100_000;
        var includeCache = !workbook.CalculationIncomplete;
        var formulaBudget = new BrowserFormula.CalculationBudget();
        var formats = new BrowserWorkbookFormats(workbook);
        var visible = workbook.VisibleWorksheets(MaxSheets);
        var sheets = visible.Select(sheet =>
        {
            var worksheet = PlainWorksheet(workbook, sheet.SheetId);
            var readOnly = workbookReadOnly || worksheet.PlainEditingReadOnly;
            var calculator = new BrowserFormula.Calculator(worksheet, formulaBudget);
            var cells = worksheet.Addresses(Grid).Select(address =>
            {
                var cell = worksheet.Value(address);
                var isFormula = cell.Type == ExcelCellType.Formula;
                var formula = isFormula && cell.RawValue is { Length: > 0 } text
                    ? text.StartsWith('=') ? text : "=" + text
                    : null;
                var (supported, result) = isFormula ? calculator.Calculate(address, cell.RawValue) : default;
                var value = cell.RawValue;
                if (isFormula)
                {
                    // Keep the existing display cache for unsupported formulas, with Calculated false.
                    value = supported ? BrowserFormula.Display(result) : null;
                    if (!supported && includeCache)
                        value = worksheet.ReadValues(address, includeFormulaCache: true).Cached?.RawValue;
                }
                if (!includeCache && worksheet.IsCalculatedCell(address))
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
                return new BrowserCell(address.ToString(), value ?? "", formula,
                    readOnly || !worksheet.IsPlainCellEditable(address, allowOrdinaryFormula: supported), result is not null,
                    scope is null ? null : RawTypes[(int)cell.Type], formats.Read(worksheet.StyleIndex(address)), resultType);
            }).ToArray();
            BrowserReadOnlyRange[] ranges = readOnly ? [] : worksheet.PlainReadOnlyRanges(Grid).Select(range =>
            {
                workbook.Charge(128);
                return new BrowserReadOnlyRange(range.Start.Row, range.Start.Column, range.End.Row, range.End.Column);
            }).ToArray();
            var rowFormats = new Dictionary<int, BrowserCellFormat>();
            foreach (var (index, style) in worksheet.PlainRowStyles(Grid.End.Row))
                rowFormats.Add(index, formats.Read(style) ?? GeneralFormat);
            var columnFormats = new Dictionary<int, BrowserCellFormat>();
            for (var index = Grid.Start.Column; index <= Grid.End.Column; index++)
                if (formats.Read(worksheet.PlainColumnStyle(index)) is { } format)
                    columnFormats.Add(index, format);
            workbook.Charge(64L * (rowFormats.Count + columnFormats.Count));
            return new BrowserSheet(sheet.Name, cells, readOnly, ranges, workbook.Date1904, rowFormats, columnFormats);
        }).ToArray();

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
        }

        return sheets;
    });

    public static MemoryStream Apply(Stream input, BrowserChange[] changes) =>
        WithWorkbook(input, (bytes, workbook) =>
        {
            var visible = workbook.VisibleWorksheets(MaxSheets).ToDictionary(sheet => sheet.Name, StringComparer.Ordinal);
            if (changes is null || changes.Length > MaxChanges)
                throw new InvalidDataException("Send at most 1,000 cell changes per save.");
            if (changes.Length == 0)
                return new MemoryStream(bytes);
            if (workbook.BlocksPlainEdits())
                throw new InvalidDataException("Open this protected, signed, or legacy shared workbook in Excel to edit it.");

            var edits = new Dictionary<uint, Dictionary<CellAddress, (ExcelCellValue? Value, BrowserCellFormat? Format)>>();
            var formats = new BrowserWorkbookFormats(workbook);
            foreach (var change in changes)
            {
                if (change?.Sheet is null || !visible.TryGetValue(change.Sheet, out var sheet))
                    throw new InvalidDataException("Choose a visible worksheet before editing a cell.");

                var address = ParseAddress(change.Address);
                var value = change.FormatOnly ? null : ParseValue(change.Value, change.Formula);
                var format = formats.Validate(change.Format);
                var worksheet = PlainWorksheet(workbook, sheet.SheetId);
                var allowOrdinaryFormula = worksheet.IsOrdinaryFormula(address) &&
                    BrowserFormula.IsSupported(worksheet.Value(address).RawValue);
                if (!worksheet.IsPlainCellEditable(address, allowOrdinaryFormula))
                    throw new InvalidDataException($"Cell {address} requires Excel. Choose an editable cell.");

                if (!edits.TryGetValue(sheet.SheetId, out var sheetEdits))
                    edits.Add(sheet.SheetId, sheetEdits = []);
                if (!sheetEdits.TryAdd(address, (value, format)))
                    throw new InvalidDataException("Send each cell address once per save.");
                workbook.Charge(240L + (value?.RawValue?.Length ?? 0) * 8L);
            }

            var changed = false;
            var valuesChanged = false;
            foreach (var (sheetId, sheetEdits) in edits)
            {
                var worksheet = workbook.Sheet(sheetId);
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

                var changedCells = worksheet.Apply(values);
                if (styles.Count > 0)
                    worksheet.ApplyStyles(styles);
                if (styles.Count == 0 && changedCells.Count == 0)
                    continue;

                workbook.MarkSheetChanged(sheetId);
                if (changedCells.Count > 0)
                    workbook.PruneCalculationChain(sheetId, changedCells);
                valuesChanged |= changedCells.Count > 0;
                changed = true;
            }
            if (!changed)
                return new MemoryStream(bytes);

            if (valuesChanged)
            {
                foreach (var sheet in workbook.ListSheets().Where(sheet => workbook.IsWorksheet(sheet.SheetId)))
                    if (PlainWorksheet(workbook, sheet.SheetId).InvalidateFormulaCaches())
                        workbook.MarkSheetChanged(sheet.SheetId);
                workbook.RequestRecalculation();
            }
            formats.Save();
            return new MemoryStream(workbook.Save());
        });

    private static ExcelWorksheet PlainWorksheet(ExcelPackage workbook, uint sheetId)
    {
        var worksheet = workbook.Sheet(sheetId);
        worksheet.ValidatePlainEditing(MaxColumns, MaxRestrictedRanges);
        return worksheet;
    }

    private static CellAddress ParseAddress(string? text)
    {
        if (text is { Length: >= 2 and <= 5 })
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
        throw new InvalidDataException("Choose a cell in A1:AZ500.");
    }

    private static ExcelCellValue ParseValue(string? value, bool formula)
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
        {
            if (!value.StartsWith('=') || !BrowserFormula.IsSupported(value))
                throw new InvalidDataException("Use a supported formula with references in A1:AZ500.");
            return ExcelCellValue.Formula(value);
        }

        if (value.Length == 0)
            return ExcelCellValue.Blank;
        return TryExcelNumber(value, out var number) ? ExcelCellValue.Number(number) : ExcelCellValue.String(value);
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

    private static T WithWorkbook<T>(Stream input, Func<byte[], ExcelPackage, T> action)
    {
        try
        {
            using var archive = new MemoryStream();
            Span<byte> buffer = stackalloc byte[8_192];
            int read;
            while ((read = input.Read(buffer)) != 0)
            {
                if (archive.Length + read > Limits.MaxPackageBytes)
                    throw new InvalidDataException("The workbook exceeds the browser's file size limit.");
                archive.Write(buffer[..read]);
            }
            var bytes = archive.ToArray();
            var budget = new ExcelMemoryBudget(Limits.MaxSessionBytes);
            budget.Charge(bytes.LongLength + archive.Capacity);
            using var workbook = new ExcelPackage(bytes, Limits, budget, requireStandardWorkbook: true);
            return action(bytes, workbook);
        }
        catch (Exception error) when (error is IOException or XmlException or ArgumentException or
            InvalidOperationException or FormatException or OverflowException or NotSupportedException)
        {
            throw new InvalidDataException("Open a valid, unencrypted .xlsx workbook in the browser.", error);
        }
    }
}
