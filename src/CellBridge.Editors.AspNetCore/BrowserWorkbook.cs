using System.Collections.Frozen;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Xml;
using CellBridge.Client;
using CellBridge.Client.Excel;

namespace CellBridge.Editors.AspNetCore;

internal sealed record BrowserSheet(string Name, BrowserCell[] Cells, bool ReadOnly,
    BrowserReadOnlyRange[] ReadOnlyRanges, bool Date1904,
    IReadOnlyDictionary<int, BrowserCellFormat> RowFormats, IReadOnlyDictionary<int, BrowserCellFormat> ColumnFormats,
    BrowserSheetLayout Layout,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserWorkbookChart[]? Charts = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] IReadOnlyDictionary<string, string>? Links = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] IReadOnlyDictionary<string, string>? Notes = null,
    bool CanEditNotes = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string[]? InvalidFormulas = null);
internal readonly record struct BrowserReadOnlyRange(int StartRow, int StartColumn, int EndRow, int EndColumn);
internal sealed record BrowserCell(string Address, string Value, string? Formula, bool ReadOnly, bool Calculated = false,
    string? RawType = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] BrowserCellFormat? Format = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? ResultType = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] uint? AppearanceId = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] int? Repeat = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool FixedImportedResult = false);
internal sealed record BrowserChange(string Sheet, string Address, string Value, bool Formula = false,
    BrowserCellFormat? Format = null, bool FormatOnly = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? LiteralType = null);

internal static partial class BrowserWorkbook
{
    private const int MaxColumns = 128;
    private const int MaxRows = ExcelPlainAutoFilter.MaxRows;
    private const int MaxChanges = 1_000;
    internal const int MaxSheets = 128;
    private const int MaxRestrictedRanges = 512;
    private const int MaxPhysicalGridCells = 250_000;
    private const int MinBlankRun = 8;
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
    private static readonly string[] RawTypes =
        Array.ConvertAll(Enum.GetNames<ExcelCellType>(), JsonNamingPolicy.CamelCase.ConvertName);

    public static BrowserSheet[] Read(Stream input, BrowserMergeScope? scope = null, BrowserFormula.CalculationCache? cache = null) =>
        WithWorkbook(input, (workbook, packageKey, reuse) => Read(workbook, packageKey, reuse, scope, cache),
            projectSavedPackage: true, trackCalculation: cache is not null);

    private static BrowserSheet[] Read(ExcelPackage workbook, string packageKey, bool reuse, BrowserMergeScope? scope,
        BrowserFormula.CalculationCache? cache)
    {
        var calculator = new BrowserFormula.WorkbookCalculator(workbook, new());
        StartCalculation(cache, calculator, packageKey, edits: null, reuse);
        var result = Project(workbook, calculator, scope);
        cache?.Store(packageKey, calculator.Snapshot());
        return result;
    }

    internal static BrowserSheet[] Preview(Stream input, BrowserChange[] changes, bool calculatedOnly = false,
        bool isolateInvalidFormulas = false, BrowserFormula.CalculationCache? cache = null) =>
        WithWorkbook(input, (workbook, packageKey, reuse) =>
        {
            var calculator = new BrowserFormula.WorkbookCalculator(workbook, new());
            List<BrowserFormula.FormulaCell> edits = [];
            ApplyChanges(workbook, calculator, changes, persist: false, out var valuesChanged, edits, isolateInvalidFormulas);
            var key = StartCalculation(cache, calculator, packageKey, edits, reuse);
            var result = Project(workbook, calculator, scope: null, preview: true, valuesChanged: valuesChanged,
                calculatedOnly: calculatedOnly);
            cache?.Store(key, calculator.Snapshot());
            return result;
        }, trackCalculation: cache is not null);

    private static BrowserSheet[] Project(ExcelPackage workbook,
        BrowserFormula.WorkbookCalculator calculator, BrowserMergeScope? scope, bool preview = false,
        bool valuesChanged = false, bool calculatedOnly = false)
    {
        var workbookReadOnly = workbook.BlocksPlainEdits();
        // A short shared string reference can expand to thousands of characters per cell in JSON.
        var remainingCharacters = 4 * 1024 * 1024;
        var remainingRecords = 100_000;
        var remainingPhysicalCells = MaxPhysicalGridCells;
        var remainingNoteCharacters = MaxProjectedNoteCharacters;
        var includeCache = !valuesChanged && !workbook.CalculationIncomplete;
        var formats = preview ? null : new BrowserWorkbookFormats(workbook);
        var visible = calculator.VisibleWorksheets;
        // A drawing can reference scalar cells on any sheet, including a sheet before the drawing's owner.
        var includeChartInputs = calculatedOnly && visible.Any(sheet => workbook.Sheet(sheet.SheetId).HasDrawing);
        IReadOnlyDictionary<string, BrowserWorkbookChart[]>? charts = null;
        var sheets = new BrowserSheet[visible.Count];
        var retries = new List<(int SheetIndex, int CellIndex, CellAddress Address, string Text)>();
        for (var sheetIndex = 0; sheetIndex < visible.Count; sheetIndex++)
        {
            var sheet = visible[sheetIndex];
            var worksheet = calculator.GetWorksheet(sheet.SheetId);
            var invalidFormulas = calculator.InvalidPreviewFormulas(sheet.SheetId);
            var readOnly = workbookReadOnly || worksheet.PlainEditingReadOnly;
            if (!readOnly)
                worksheet.PrepareSharedFormulaEditing(Grid, (address, formula) => calculator.CanAuthor(sheet.SheetId, address, formula));
            var appearances = preview ? null : new Dictionary<uint, BrowserCellAppearance>();
            var defaultAppearance = formats?.ReadAppearance(0);
            uint? AppearanceId(uint style)
            {
                var appearance = style == 0 ? defaultAppearance : formats?.ReadAppearance(style);
                if (appearance is null)
                {
                    if (style == 0 || defaultAppearance is null)
                        return null;
                    // A distinct style can clear every appearance property from style zero.
                    appearance = BrowserWorkbookFormats.EmptyAppearance;
                }
                if (appearances!.TryAdd(style, appearance))
                    workbook.Charge(320);
                return style;
            }
            AppearanceId(0);
            var cells = new List<BrowserCell>();
            var blankStart = default(CellAddress);
            var blankStyle = 0u;
            var blankReadOnly = false;
            var blankLength = 0;
            foreach (var gridCell in worksheet.GridCells(Grid))
            {
                if (--remainingPhysicalCells < 0)
                    throw new InvalidDataException("This workbook has too much data for the browser grid.");
                var address = gridCell.Address;
                var cell = gridCell.ReadValue(ignoreCalculatedResult: valuesChanged);
                if (cell.Type == ExcelCellType.Blank)
                {
                    if (preview)
                        continue;
                    var styleIndex = gridCell.Style;
                    var isReadOnly = readOnly || !gridCell.IsEditable(styleIndex, allowOrdinaryFormula: false);
                    if (blankLength > 0 && address.Row == blankStart.Row &&
                        address.Column == blankStart.Column + blankLength && blankStyle == styleIndex &&
                        blankReadOnly == isReadOnly)
                    {
                        blankLength++;
                        continue;
                    }
                    FlushBlanks();
                    blankStart = address;
                    blankStyle = styleIndex;
                    blankReadOnly = isReadOnly;
                    blankLength = 1;
                    continue;
                }

                FlushBlanks();
                var isFormula = cell.Type == ExcelCellType.Formula;
                var canRetry = false;
                var (supported, value, resultType, fixedImportedResult, canAuthor) = isFormula
                    ? calculator.CalculateForDisplay(sheet.SheetId, address, cell.RawValue, out canRetry)
                    : default;
                if (canRetry)
                    retries.Add((sheetIndex, cells.Count, address, cell.RawValue!));
                var formula = isFormula && invalidFormulas?.Contains(address) != true && cell.RawValue is { Length: > 0 } text
                    ? (text.StartsWith('=') ? "" : "=") + (supported ? BrowserFormula.DisplayFormula(text) : text)
                    : null;
                var calculated = resultType is not null;
                if (isFormula)
                {
                    if (!calculated && !supported && !fixedImportedResult && includeCache && gridCell.FormulaCache is { } cache)
                    {
                        value = cache.RawValue;
                        resultType = cache.Type;
                    }
                }
                else if (includeCache || valuesChanged || !worksheet.IsCalculatedCell(address))
                    value = cell.RawValue;
                var characters = (value?.Length ?? 0) + (formula?.Length ?? 0);
                ChargeRecords(1, characters);
                var style = gridCell.Style;
                if (calculatedOnly && !includeChartInputs && !calculated && !canRetry)
                {
                    // Still validate cells that the full projection would visit.
                    if (!readOnly)
                        _ = gridCell.IsEditable(style, canAuthor, allowSharedFormula: true);
                    continue;
                }
                var appearance = style == 0 ? null : AppearanceId(style);
                cells.Add(new BrowserCell(gridCell.Reference, value ?? "", formula,
                    readOnly || !gridCell.IsEditable(style, canAuthor, allowSharedFormula: true), calculated,
                    RawTypes[(int)cell.Type], formats?.Read(style), ResultType(resultType), appearance,
                    FixedImportedResult: fixedImportedResult && calculated));
            }
            FlushBlanks();

            void FlushBlanks()
            {
                if (blankLength == 0)
                    return;
                var compact = blankLength >= MinBlankRun;
                var records = compact ? 1 : blankLength;
                ChargeRecords(records, characters: 0);
                var format = formats?.Read(blankStyle);
                var appearance = blankStyle == 0 ? null : AppearanceId(blankStyle);
                for (var offset = 0; offset < records; offset++)
                {
                    var address = blankStart with { Column = blankStart.Column + offset };
                    cells.Add(new BrowserCell(address.ToString(), "", null, blankReadOnly,
                        RawType: "blank", Format: format, AppearanceId: appearance, Repeat: compact ? blankLength : null));
                }
                blankLength = 0;
            }

            if (worksheet.HasDrawing)
                charts ??= BrowserWorkbookCharts.Read(workbook);
            var sheetCharts = charts?.GetValueOrDefault(sheet.Name);
            if (formats is null)
            {
                // The preview endpoint returns calculated cells and charts. Chart refresh also uses scalar cells.
                sheets[sheetIndex] = new BrowserSheet(sheet.Name, cells.ToArray(), readOnly, [], workbook.Date1904,
                    NoFormats, NoFormats, PreviewLayout, sheetCharts,
                    InvalidFormulas: invalidFormulas?.Order().Select(address => address.ToString()).ToArray());
                continue;
            }

            BrowserReadOnlyRange[] ranges = readOnly ? [] : worksheet.PlainReadOnlyRanges(Grid, allowSharedFormulas: true).Select(range =>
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
                readOnly, workbook, sheet.SheetId, calculator.NamedRanges(sheet.SheetId), calculator.LocalNamedRanges(sheet.SheetId));
            workbook.Charge(64L * (layout.RowHeights.Count + layout.ColumnWidths.Count + layout.Merges.Length));
            foreach (var rangesByName in new[] { layout.NamedRanges, layout.LocalNamedRanges })
                if (rangesByName is not null)
                    foreach (var (name, range) in rangesByName)
                        ChargeRecords(0, name.Length + range.Length);
            var links = readOnly ? null : ReadExternalLinks(workbook, sheet.SheetId, worksheet, calculator);
            if (links is not null)
                foreach (var (address, url) in links)
                    ChargeRecords(0, address.Length + url.Length);
            var (notes, canEditNotes) = readOnly ? default :
                ReadNotes(workbook, sheet.SheetId, worksheet, layout, ref remainingNoteCharacters);
            sheets[sheetIndex] = new BrowserSheet(sheet.Name, cells.ToArray(), readOnly, ranges, workbook.Date1904,
                rowFormats, columnFormats, layout, sheetCharts, links, notes, canEditNotes);
        }

        // Finish the first pass before retrying so worksheet dependencies have their own allowances.
        foreach (var (sheetIndex, cellIndex, address, text) in retries)
        {
            if (calculator.RetryForDisplay(visible[sheetIndex].SheetId, address, text) is not { } result)
                continue;
            var value = result.Value ?? "";
            ChargeRecords(0, value.Length);
            var cells = sheets[sheetIndex].Cells;
            cells[cellIndex] = cells[cellIndex] with { Value = value, Calculated = true, ResultType = ResultType(result.Type) };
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

        if (!preview)
            BrowserWorkbookTables.ProjectEditableHeaders(workbook, visible, sheets);
        var refreshed = BrowserWorkbookCharts.Refresh(sheets);
        if (calculatedOnly && (includeChartInputs || retries.Count != 0))
            for (var index = 0; index < refreshed.Length; index++)
            {
                var sheet = refreshed[index];
                refreshed[index] = sheet with { Cells = Array.FindAll(sheet.Cells, static cell => cell.Calculated) };
            }
        return refreshed;

        void ChargeRecords(int count, int characters)
        {
            remainingRecords -= count;
            remainingCharacters -= characters;
            if (remainingRecords < 0 || remainingCharacters < 0)
                throw new InvalidDataException("This workbook has too much data for the browser grid.");
            workbook.Charge(128L * count + characters * 2L);
        }
    }

    private static string? ResultType(ExcelCellType? result) => result switch
    {
        null => null,
        ExcelCellType.String => "text",
        var type => RawTypes[(int)type]
    };

    public static MemoryStream Apply(Stream input, BrowserChange[] changes, BrowserFormula.CalculationCache? cache = null) =>
        PrepareCellSave(input, changes, scope: null, cache).Package;

    internal static (MemoryStream Package, Func<BrowserMergeScope?, BrowserSheet[]>? Read) PrepareCellSave(
        Stream input, BrowserChange[] changes, BrowserMergeScope? scope, BrowserFormula.CalculationCache? cache = null) =>
        WithWorkbook<(MemoryStream, Func<BrowserMergeScope?, BrowserSheet[]>?)>(input, (workbook, packageKey, reuse) =>
        {
            var calculator = new BrowserFormula.WorkbookCalculator(workbook, new());
            List<BrowserFormula.FormulaCell> edits = [];
            if (!ApplyChanges(workbook, calculator, changes, persist: true, out var valuesChanged, edits))
            {
                // A no-op returns the exact validated input array. Project it while its ZIP and parsed
                // worksheets are still open. Style edits may have touched the in-memory style table.
                if (scope is not null && changes.All(static change => change.Format is null))
                {
                    var sheets = Read(workbook, packageKey, reuse, scope, cache);
                    return (workbook.UnchangedForEditor(), _ => sheets);
                }
                return (workbook.UnchangedForEditor(), null);
            }

            StartCalculation(cache, calculator, packageKey, edits, reuse,
                previewMatches: changes.All(static change => change.Format is null));
            if (valuesChanged && !workbook.MacroEnabled)
                BrowserWorkbookCharts.RefreshCaches(workbook, calculator);
            var output = SaveCalculation(cache, workbook, calculator, out var key);
            // The owned output is read-only. Reuse its calculation key, but always parse and validate
            // the serialized workbook before publishing edits.
            return (output, key is null ? null : merge => WithWorkbook(output,
                (saved, _, useCache) => Read(saved, key, useCache, merge, cache), projectSavedPackage: true, knownKey: key));
        }, trackCalculation: cache is not null);

    private static bool ApplyChanges(ExcelPackage workbook, BrowserFormula.WorkbookCalculator calculator,
        BrowserChange[] changes, bool persist, out bool valuesChanged, List<BrowserFormula.FormulaCell> effectiveEdits,
        bool isolateInvalidFormulas = false)
    {
        valuesChanged = false;
        if (changes is null || changes.Length > MaxChanges)
            throw InputError("Send at most 1,000 cell changes per save.");
        if (changes.Length == 0)
            return false;
        if (workbook.BlocksPlainEdits())
            throw InputError("Open this protected, signed, or legacy shared workbook in Excel to edit it.");

        var visible = calculator.VisibleWorksheets.ToDictionary(sheet => sheet.Name, StringComparer.Ordinal);
        var edits = new Dictionary<uint, Dictionary<CellAddress, (ExcelCellValue? Value, BrowserCellFormat? Format)>>();
        var exactNumbers = new Dictionary<uint, HashSet<CellAddress>>();
        var listSources = new HashSet<(uint Sheet, CellRange Range)>();
        var formats = new BrowserWorkbookFormats(workbook);
        foreach (var change in changes)
        {
            if (change?.Sheet is null || !visible.TryGetValue(change.Sheet, out var sheet))
                throw InputError("Choose a visible worksheet before editing a cell.");

            var address = ParseAddress(change.Address);
            var format = formats.Validate(change.Format);
            var worksheet = calculator.GetWorksheet(sheet.SheetId);
            var allowOrdinaryFormula = worksheet.IsOrdinaryFormula(address) &&
                calculator.CanAuthor(sheet.SheetId, address, worksheet.Value(address).RawValue);
            if (!worksheet.IsPlainCellEditable(address, allowOrdinaryFormula))
            {
                worksheet.PrepareSharedFormulaEditing(Grid, (member, formula) => calculator.CanAuthor(sheet.SheetId, member, formula));
                if (!worksheet.IsPlainCellEditable(address, allowOrdinaryFormula, allowSharedFormula: true))
                    throw InputError($"Cell {address} requires Excel. Choose an editable cell.");
            }

            if (change.LiteralType is not (null or "string" or "number") ||
                change.LiteralType is not null && (change.Formula || change.FormatOnly))
                throw InputError($"Cell {address}: Use a literal type of string or number for a value edit.");
            var validation = worksheet.PlainValidation(address);
            var value = change.FormatOnly ? null : ParseValue(change.Value, change.Formula, change.LiteralType,
                validation is { Choices: not null, LiteralList: false });
            if (value is not null && worksheet.Value(address) is { Type: ExcelCellType.Number, RawValue: { } original } &&
                !ExcelPlainValidation.TryExcelNumber(original, out _, stored: true))
                throw InputError($"Cell {address}: Use Excel to replace this stored number.");
            if (validation is not null)
            {
                if (format is not null || value is null || !validation.Accepts(value))
                    throw InputError($"Cell {address}: Enter a value that satisfies the cell's validation.");
                if (validation.SourceSheet is { } sourceSheet && validation.SourceRange is { } sourceRange)
                    listSources.Add((sourceSheet, sourceRange));
            }
            if (value?.Type == ExcelCellType.Formula)
            {
                var startsWithEquals = change.Value.StartsWith('=');
                if (!startsWithEquals || !calculator.CanAuthor(sheet.SheetId, address, change.Value) ||
                    BrowserFormula.StoreTableSelectors(value.RawValue!) is not { } stored)
                {
                    if (persist || !isolateInvalidFormulas || !startsWithEquals)
                    {
                        var error = new FormulaEditException(change.Sheet, address);
                        throw new InvalidDataException(error.Message, error);
                    }

                    workbook.Charge(change.Value.Length * 8L);
                    calculator.IsolateInvalidPreviewFormula(sheet.SheetId, address);
                    // Keep the cell a formula so worksheet formula restrictions still apply.
                    value = value with { RawValue = "#VALUE!" };
                }
                else
                    value = value with { RawValue = ExcelFormula.FormatFutureFunctionCalls(stored, persist: true) };
            }

            if (!edits.TryGetValue(sheet.SheetId, out var sheetEdits))
                edits.Add(sheet.SheetId, sheetEdits = []);
            if (!sheetEdits.TryAdd(address, (value, format)))
                throw InputError("Send each cell address once per save.");
            if (change.LiteralType == "number")
            {
                if (!exactNumbers.TryGetValue(sheet.SheetId, out var addresses))
                    exactNumbers.Add(sheet.SheetId, addresses = []);
                addresses.Add(address);
            }
            workbook.Charge(240L + (value?.RawValue?.Length ?? 0) * 8L);
        }

        foreach (var (sourceSheet, sourceRange) in listSources)
            if (edits.TryGetValue(sourceSheet, out var sourceEdits) &&
                sourceEdits.Any(edit => edit.Value.Value is not null && sourceRange.Contains(edit.Key)))
                throw InputError("Save changes to the dropdown source separately before choosing a value.");

        var changed = false;
        List<BrowserFormula.FormulaCell>? changedValueCells = persist ? [] : null;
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

            var normalizedCells = worksheet.NormalizeEditedSharedFormulas(values);
            var changedCells = worksheet.Apply(values, persist, exactNumbers.GetValueOrDefault(sheetId));
            valuesChanged |= changedCells.Count > 0;
            if (changedValueCells is not null)
                foreach (var address in changedCells)
                    changedValueCells.Add(new(sheetId, address));
            changedCells.UnionWith(normalizedCells);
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
                foreach (var address in styles.Keys)
                    if (!changedCells.Contains(address))
                        effectiveEdits.Add(new(sheetId, address));
            }
            foreach (var address in changedCells)
                effectiveEdits.Add(new(sheetId, address));
            changed = true;
        }
        if (!changed || !persist)
            return changed;

        if (valuesChanged)
        {
            InvalidateAffectedFormulaCaches(workbook, calculator, changedValueCells!);
            workbook.RequestRecalculation();
        }
        formats.Save();
        return true;
    }

    internal sealed class FormulaEditException(string sheet, CellAddress address) : Exception(
        $"Check the formula in {sheet}!{address}. Use supported functions, references in {Grid} on visible sheets, and commas between arguments.")
    {
        internal string Sheet { get; } = sheet;
        internal CellAddress Address { get; } = address;
    }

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
        throw InputError($"Choose a cell in {Grid}.");
    }

    private static ExcelCellValue ParseValue(string? value, bool formula, string? literalType, bool textOnly)
    {
        if (value is null || value.Length > 32_767)
            throw InputError("Use text or a number up to 32,767 characters in each cell.");
        try
        {
            XmlConvert.VerifyXmlChars(value);
        }
        catch (XmlException)
        {
            throw InputError("Remove unsupported control characters from the edited cell.");
        }

        if (formula)
            return ExcelCellValue.Formula(value);

        if (literalType == "number")
        {
            if (!ExcelPlainValidation.TryExcelNumber(value, out _, stored: true))
                throw InputError("Enter a stored number within Excel's numeric limits and up to 32 characters.");
            return new ExcelCellValue(ExcelCellType.Number, value);
        }
        if (literalType == "string")
            return ExcelCellValue.String(value);
        if (value.Length == 0)
            return ExcelCellValue.Blank;
        return !textOnly && ExcelPlainValidation.TryExcelNumber(value, out var number)
            ? ExcelCellValue.Number(number) : ExcelCellValue.String(value);
    }

    private static T WithWorkbook<T>(Stream input, Func<ExcelPackage, T> action) =>
        WithWorkbook(input, (workbook, _, _) => action(workbook), trackCalculation: false);

    private static T WithWorkbook<T>(Stream input, Func<ExcelPackage, string, bool, T> action,
        bool projectSavedPackage = false, bool trackCalculation = true, string? knownKey = null)
    {
        try
        {
            var package = RawOfficeZip.EditorInput.Read(input, Limits.MaxPackageBytes,
                "The workbook exceeds the browser's file size limit.", projectSavedPackage);
            var key = knownKey ?? (trackCalculation ? ComputeCacheKey(package) : "");
            try
            {
                return Run(reuse: trackCalculation);
            }
            catch (BrowserFormula.RetryColdCalculation)
            {
                return Run(reuse: false);
            }

            T Run(bool reuse)
            {
                var budget = new PackageMemoryBudget(Limits.MaxSessionBytes);
                budget.Charge(package.AllocatedBytes + package.BufferCapacity);
                using var workbook = new ExcelPackage(package, Limits, budget);
                return action(workbook, key, reuse);
            }
        }
        catch (Exception error) when (error is IOException or XmlException or ArgumentException or
            InvalidOperationException or FormatException or OverflowException or NotSupportedException)
        {
            throw new InvalidDataException("Open a valid, unencrypted .xlsx or .xlsm workbook in the browser.", error);
        }
    }

    private static string ComputeCacheKey(RawOfficeZip.EditorInput package) =>
        package.KnownPackageDigest ?? Convert.ToHexString(SHA256.HashData(package.Content));
}
