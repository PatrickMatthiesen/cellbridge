using System.Globalization;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookStructure
{
    internal static IReadOnlyList<BrowserWorkbookVisuals.ShiftedChart> Apply(ExcelPackage package, uint sheetId, WorkbookPart book, WorksheetPart sheet,
        BrowserWorkbookEdit edit)
    {
        var range = ReadRange(edit.Range);
        if (!BrowserWorkbook.Grid.Contains(range.Start) || !BrowserWorkbook.Grid.Contains(range.End))
            throw new InvalidDataException("Choose a range inside the browser grid.");

        var worksheet = Root(sheet);
        GuardAutoFilterStructure(worksheet, range, edit.Kind);
        switch (edit.Kind)
        {
            case "insertRow" or "deleteRow" or "insertColumn" or "deleteColumn":
                var rows = edit.Kind is "insertRow" or "deleteRow";
                var charts = Shift(package, sheetId, book, sheet, new(rows, rows ? range.Start.Row : range.Start.Column,
                    edit.Kind is "insertRow" or "insertColumn"));
                Stamp(worksheet);
                return charts;
            case "rowHeight" or "columnWidth":
                var hidden = ReadVisibility(edit);
                var editRows = edit.Kind == "rowHeight";
                double? size = hidden is null ? ReadSize(edit.Size, editRows ? 409 : 255) : null;
                if (editRows)
                    EditRows(worksheet, range, size, hidden);
                else
                    EditColumns(worksheet, range, size, hidden);
                break;
            case "merge" or "split":
                EditMerge(package, sheetId, sheet, range, edit.Kind == "split");
                break;
            default:
                throw new InvalidDataException("Choose a supported worksheet structure edit.");
        }
        return [];
    }

    private static bool? ReadVisibility(BrowserWorkbookEdit edit) => edit switch
    {
        { Type: null } => null,
        { Type: "hide", Size: null } => true,
        { Type: "unhide", Size: null } => false,
        _ => throw new InvalidDataException("Specify a size, or use hide or unhide without a size.")
    };

    private static double ReadSize(double? size, int maximum) =>
        size is { } value && double.IsFinite(value) && value >= 0 && value <= maximum
            ? value
            : throw new InvalidDataException($"Choose a size between 0 and {maximum}.");

    private static CellRange ReadRange(string? text) =>
        ExcelPlainTable.TryRange(text, out var range)
            ? range
            : throw new InvalidDataException("Choose a valid Excel cell or range.");

    private static void GuardAutoFilterStructure(Worksheet worksheet, CellRange range, string kind)
    {
        var filter = worksheet.GetFirstChild<AutoFilter>();
        if (filter?.HasChildren != true && worksheet.GetFirstChild<SheetProperties>()?.FilterMode?.Value != true)
            return;
        if (!ExcelPlainAutoFilter.TryRange(filter?.Reference?.Value, out var active) || (kind switch
        {
            "rowHeight" => range.Start.Row <= active.End.Row && range.End.Row >= active.Start.Row,
            "columnWidth" => range.Start.Column <= active.End.Column && range.End.Column >= active.Start.Column,
            "merge" or "split" => ExcelPlainTable.Intersects(range, active),
            _ => true
        }))
            throw BrowserWorkbook.InputError("Clear saved filters before making this worksheet structure change.");
    }

    internal static void ApplyAutoFilterRowMask(Worksheet worksheet, CellRange range, bool[] hiddenRows)
    {
        var data = Data(worksheet);
        using var rows = ReadRows(data).GetEnumerator();
        var hasRow = rows.MoveNext();
        for (var offset = 0; offset < hiddenRows.Length; offset++)
        {
            var index = range.Start.Row + offset + 1;
            while (hasRow && rows.Current.Index < index)
                hasRow = rows.MoveNext();
            var hidden = hiddenRows[offset];
            if (hasRow && rows.Current.Index == index)
            {
                var row = rows.Current.Element;
                if ((row.Hidden?.Value == true) != hidden)
                    row.Hidden = hidden ? true : null;
            }
            else if (hidden)
            {
                var row = new Row { RowIndex = (uint)index, Hidden = true };
                if (hasRow)
                    data.InsertBefore(row, rows.Current.Element);
                else
                    data.Append(row);
            }
        }
    }

    private static void EditRows(Worksheet sheet, CellRange range, double? height, bool? hidden)
    {
        var data = Data(sheet);
        using var rows = ReadRows(data).GetEnumerator();
        var hasRow = rows.MoveNext();
        for (var index = range.Start.Row; index <= range.End.Row; index++)
        {
            while (hasRow && rows.Current.Index < index)
                hasRow = rows.MoveNext();

            Row row;
            if (hasRow && rows.Current.Index == index)
                row = rows.Current.Element;
            else if (hidden == false)
                continue;
            else
            {
                row = new Row { RowIndex = (uint)index };
                if (hasRow)
                    data.InsertBefore(row, rows.Current.Element);
                else
                    data.Append(row);
            }
            if (height is { } size)
            {
                row.Height = size;
                row.CustomHeight = true;
            }
            else if (hidden == false)
            {
                if (row.Height?.Value == 0)
                {
                    row.Height = null;
                    row.CustomHeight = null;
                }
                else if (row.Hidden?.Value != true)
                    continue;
            }
            row.Hidden = (hidden ?? (height == 0)) ? true : null;
        }
    }

    private static void EditColumns(Worksheet sheet, CellRange range, double? width, bool? hidden)
    {
        var (container, columns) = ReadColumns(sheet);
        var first = range.Start.Column;
        var last = range.End.Column;
        var next = first;
        var updated = new List<Column>();
        var changed = false;
        foreach (var (column, min, max) in columns)
        {
            if (hidden != false && next <= last && next < min)
            {
                var gapEnd = Math.Min(last, min - 1);
                updated.Add(Edit(null, next, gapEnd));
                next = gapEnd + 1;
            }
            if (max < first || min > last ||
                hidden == false && column.Hidden?.Value != true && column.Width?.Value != 0)
            {
                updated.Add(CopyColumn(column, min, max));
                continue;
            }

            var start = Math.Max(first, min);
            var end = Math.Min(last, max);
            if (min < first)
                updated.Add(CopyColumn(column, min, first - 1));
            updated.Add(Edit(column, start, end));
            next = end + 1;
            if (last < max)
                updated.Add(CopyColumn(column, last + 1, max));
        }
        if (hidden != false && next <= last)
            updated.Add(Edit(null, next, last));
        if (changed)
            WriteColumns(sheet, container, updated);
        return;

        Column Edit(Column? existing, int min, int max)
        {
            var column = CopyColumn(existing, min, max);
            if (width is { } size)
            {
                column.Width = size;
                column.CustomWidth = true;
                column.BestFit = null;
            }
            else if (hidden == false && column.Width?.Value == 0)
            {
                column.Width = null;
                column.CustomWidth = null;
            }
            column.Hidden = (hidden ?? (width == 0)) ? true : null;
            changed = true;
            return column;
        }
    }

    private static void EditMerge(ExcelPackage package, uint sheetId, WorksheetPart part, CellRange range, bool split)
    {
        var validations = BrowserWorkbook.RequireValidationEditRanges(package, sheetId);
        var sheet = Root(part);
        var sections = sheet.Elements<MergeCells>().Take(2).ToArray();
        if (sections.Length > 1)
            throw Unsupported("multiple merged-cell sections");
        var merges = sections.SingleOrDefault();
        var overlapping = merges?.Elements<MergeCell>()
            .Select(cell => (Cell: cell, Range: ReadRange(cell.Reference?.Value)))
            .Where(item => ExcelPlainTable.Intersects(range, item.Range)).ToArray() ?? [];
        if (split)
        {
            if (overlapping.Any(item => !BrowserWorkbook.Grid.Contains(item.Range.End)))
                throw new InvalidDataException("Open Excel to split a merged range outside the browser grid.");
            foreach (var item in overlapping)
                BrowserWorkbook.RejectValidationOverlap(validations, item.Range);
            foreach (var item in overlapping)
                item.Cell.Remove();
            if (merges is not null)
                UpdateMergeCount(merges);
            return;
        }

        BrowserWorkbook.RejectValidationOverlap(validations, range);
        if (range.Start == range.End || overlapping is [{ Range: var existing }] && existing == range)
            return;
        if (overlapping.Length != 0)
            throw new InvalidDataException("Split the overlapping merged cells first.");
        if (part.TableDefinitionParts.Any(table => ExcelPlainTable.Intersects(range, ReadRange(table.Table?.Reference?.Value))))
            throw new InvalidDataException("Choose cells outside Excel tables to merge.");
        if (sheet.Elements<Hyperlinks>().SelectMany(links => links.Elements<Hyperlink>())
            .Any(link => ExcelPlainTable.Intersects(range, ReadRange(link.Reference?.Value))))
            throw new InvalidDataException("Choose cells without hyperlinks to merge.");
        BrowserWorkbook.ValidateNoteMerge(package, sheetId, range);

        foreach (var (row, index) in ReadRows(Data(sheet)))
        {
            foreach (var (cell, address) in ReadCells(row, index))
            {
                if (cell.CellFormula?.Reference?.Value is { } reference &&
                    ExcelPlainTable.Intersects(range, ReadRange(reference)))
                    throw new InvalidDataException("Choose cells outside shared and array formulas to merge.");
                if (address != range.Start && range.Contains(address) &&
                    (cell.CellFormula is not null || cell.CellValue is not null || cell.InlineString is not null ||
                     cell.CellMetaIndex is not null || cell.ValueMetaIndex is not null))
                    throw new InvalidDataException("Clear the other cells before merging. The upper-left cell keeps its value.");
            }
        }

        if (merges is null)
        {
            merges = new MergeCells();
            sheet.AddChild(merges);
        }
        merges.Append(new MergeCell { Reference = range.ToString() });
        UpdateMergeCount(merges);
    }

    private static IReadOnlyList<BrowserWorkbookVisuals.ShiftedChart> Shift(ExcelPackage package, uint sheetId,
        WorkbookPart book, WorksheetPart part, AxisShift shift)
    {
        var worksheet = Root(part);
        var workbook = book.Workbook ?? throw new InvalidDataException("The workbook has no workbook data.");
        if (workbook.CalculationProperties?.ReferenceMode?.Value == ReferenceModeValues.R1C1 ||
            workbook.ChildElements.Any(child => child is WorkbookExtensionList or CustomWorkbookViews) ||
            book.Parts.Any(pair => pair.OpenXmlPart is not
                (WorksheetPart or SharedStringTablePart or WorkbookStylesPart or ThemePart or CalculationChainPart)))
            throw Unsupported("workbook dependencies");

        if (worksheet.ChildElements.Any(child => child is not (SheetProperties or SheetDimension or SheetViews or
                SheetFormatProperties or Columns or SheetData or AutoFilter or MergeCells or PrintOptions or PageMargins
                or PageSetup or HeaderFooter or TableParts or ConditionalFormatting or Drawing or LegacyDrawing
                or DataValidations or Hyperlinks)) ||
            part.Parts.Any(pair => pair.OpenXmlPart is not (TableDefinitionPart or SpreadsheetPrinterSettingsPart or
                DrawingsPart or WorksheetCommentsPart or VmlDrawingPart)))
            throw Unsupported("worksheet dependencies");
        var hasNotes = worksheet.GetFirstChild<LegacyDrawing>() is not null ||
            part.Parts.Any(pair => pair.OpenXmlPart is WorksheetCommentsPart or VmlDrawingPart);
        if (hasNotes && !BrowserWorkbook.HasGeneratedNotes(package, sheetId))
            throw Unsupported("worksheet drawing or comment dependencies");
        ShiftFrozenViews(worksheet, shift);

        var sheets = workbook.Sheets?.Elements<Sheet>().ToArray() ?? [];
        var target = Array.FindIndex(sheets, sheet => sheet.Id?.Value is { } id &&
            book.TryGetPartById(id, out var candidate) && candidate == part);
        if (target < 0 || sheets[target].Name?.Value is not { Length: > 0 } name)
            throw Unsupported("worksheet identity");

        var worksheets = new List<(WorksheetPart Part, string Name)>(sheets.Length);
        var namedSheets = new Dictionary<string, (WorksheetPart Part, bool Visible)>(StringComparer.OrdinalIgnoreCase);
        foreach (var entry in sheets)
        {
            if (entry.Id?.Value is not { } id || !book.TryGetPartById(id, out var related) || related is not WorksheetPart candidate ||
                entry.Name?.Value is not { Length: > 0 } sheetName ||
                !namedSheets.TryAdd(sheetName, (candidate, entry.State?.Value is null || entry.State?.Value == SheetStateValues.Visible)))
                throw Unsupported("worksheet identity");
            var candidateSheet = Root(candidate);
            if (candidate != part &&
                (candidateSheet.ChildElements.Any(child => child is WorksheetExtensionList or CustomSheetViews) ||
                 (candidateSheet.GetFirstChild<LegacyDrawing>() is not null ||
                  candidate.Parts.Any(pair => pair.OpenXmlPart is WorksheetCommentsPart or VmlDrawingPart)) &&
                    (entry.SheetId?.Value is not { } candidateId || !BrowserWorkbook.HasGeneratedNotes(package, candidateId))))
                throw Unsupported("cross-sheet dependencies");

            ShiftValidations(package, entry.SheetId?.Value, candidateSheet, namedSheets[sheetName].Visible,
                candidate == part ? shift : null);
            worksheets.Add((candidate, sheetName));
        }

        var linkMerges = new Dictionary<WorksheetPart, CellRange[]>();
        foreach (var (candidate, sheetName) in worksheets)
        {
            ShiftInternalLinks(candidate, part, namedSheets[sheetName].Visible, namedSheets, linkMerges, shift);
            if (candidate != part)
                BrowserWorkbookVisuals.ShiftRules(Root(candidate), null);
        }

        var tables = ReadTableShifts(worksheets, part, shift);
        var deletedColumns = new DeletedTableColumns(tables, shift);
        var newCells = ShiftTables(tables, name, shift, deletedColumns);
        long formulaExpansionBudget = BrowserWorkbook.Limits.MaxPartBytes;
        foreach (var (candidate, sheetName) in worksheets)
            ShiftFormulas(Root(candidate), sheetName, name, candidate == part, shift, deletedColumns,
                ref formulaExpansionBudget);

        if (workbook.DefinedNames is { } names)
            foreach (var definition in names.Elements<DefinedName>())
            {
                var index = definition.LocalSheetId?.Value;
                var context = index is null ? null : index < sheets.Length ? sheets[index.Value].Name?.Value
                    : throw Unsupported("defined name scope");
                var formula = RewriteFormula(definition.Text, context, name, shift, definedName: true,
                    checkStructured: deletedColumns.Check);
                if (formula != definition.Text)
                    definition.Text = formula;
            }

        if (worksheet.GetFirstChild<AutoFilter>() is { } filter)
        {
            var range = ReadRange(filter.Reference?.Value);
            if (filter.HasChildren || (shift.Rows && !shift.Insert && shift.Index == range.Start.Row))
                throw Unsupported("an active filter or filter header");
            if (shift.Map(range) is { } moved)
                filter.Reference = moved.ToString();
            else
                filter.Remove();
        }

        if (worksheet.GetFirstChild<MergeCells>() is { } merges)
        {
            foreach (var merge in merges.Elements<MergeCell>().ToArray())
            {
                var original = ReadRange(merge.Reference?.Value);
                if (shift.Map(original) is not { } moved || moved.Start == moved.End)
                    merge.Remove();
                else
                    merge.Reference = moved.ToString();
            }
            UpdateMergeCount(merges);
        }

        if (!shift.Rows)
        {
            var (container, columns) = ReadColumns(worksheet);
            var moved = new List<Column>();
            foreach (var (column, min, max) in columns)
                if (shift.Map(min, max, clipAtGridEdge: true) is { } bounds)
                    moved.Add(CopyColumn(column, bounds.First, bounds.Last));
            WriteColumns(worksheet, container, moved);
        }

        ShiftCells(worksheet, shift);
        AddShiftedTableCells(worksheet, newCells);
        BrowserWorkbookVisuals.ShiftRules(worksheet, shift);
        var charts = BrowserWorkbookVisuals.ShiftCharts(package, book, part, namedSheets, shift);
        if (hasNotes)
            BrowserWorkbook.ShiftNotes(package, sheetId, part, shift);
        worksheet.SheetDimension?.Remove();
        BrowserWorkbook.InvalidateCalculation(book, workbook).ForceFullCalculation = true;
        return charts;
    }

    private static void ShiftFormulas(Worksheet sheet, string context, string target, bool editedSheet, AxisShift shift,
        DeletedTableColumns deletedColumns, ref long formulaExpansionBudget)
    {
        PrepareSpecialFormulas(sheet, editedSheet, shift, Rewrite, ref formulaExpansionBudget);
        foreach (var (row, index) in ReadRows(Data(sheet)))
        {
            if (editedSheet && row.ChildElements.Any(child => child is not Cell))
                throw Unsupported("worksheet row extensions");
            foreach (var (cell, address) in ReadCells(row, index))
            {
                if (editedSheet && (cell.CellMetaIndex is not null || cell.ValueMetaIndex is not null ||
                    cell.ChildElements.Any(child => child is not (CellFormula or CellValue or InlineString))))
                    throw Unsupported("worksheet cell extensions");
                if (cell.CellFormula is not { } formula)
                    continue;
                if (formula.FormulaType?.Value == CellFormulaValues.Array)
                    continue;
                if (formula.FormulaType?.Value is { } type && type != CellFormulaValues.Normal ||
                    formula.GetAttributes().Any(attribute => attribute.LocalName is not ("t" or "ca")) ||
                    cell.CellMetaIndex is not null || cell.ValueMetaIndex is not null)
                    throw Unsupported("data table or unsupported cell formulas");
                if (editedSheet && !shift.Insert && shift.Coordinate(address) == shift.Index)
                    continue;

                var rewritten = Rewrite(formula.Text, address);
                if (rewritten != formula.Text)
                    formula.Text = rewritten;
                // Even a formula with the same text may depend on a changed range or another sheet.
                cell.CellValue = null;
            }
        }

        string Rewrite(string formula, CellAddress address) => RewriteFormula(formula, context, target, shift,
            checkStructured: (table, selector) => deletedColumns.Check(table, selector, editedSheet, address));
    }

    private static void ShiftCells(Worksheet sheet, AxisShift shift)
    {
        foreach (var (row, index) in ReadRows(Data(sheet), snapshot: true))
        {
            var newRow = shift.Rows ? shift.MapPoint(index) : index;
            if (newRow is null)
            {
                row.Remove();
                continue;
            }
            row.RowIndex = (uint)newRow.Value;
            row.Spans = null;
            foreach (var (cell, address) in ReadCells(row, index, snapshot: true))
            {
                var newColumn = shift.Rows ? address.Column : shift.MapPoint(address.Column);
                if (newColumn is null)
                    cell.Remove();
                else
                    cell.CellReference = new CellAddress(newRow.Value, newColumn.Value).ToString();
            }
        }
    }

    private static Worksheet Root(WorksheetPart part) =>
        part.Worksheet ?? throw new InvalidDataException("The worksheet has no worksheet data.");

    private static SheetData Data(Worksheet sheet) =>
        sheet.GetFirstChild<SheetData>() ?? throw new InvalidDataException("The worksheet has no sheet data.");

    private static IEnumerable<(Row Element, int Index)> ReadRows(SheetData data, bool snapshot = false)
    {
        var previous = 0;
        var rows = data.Elements<Row>();
        foreach (var row in snapshot ? rows.ToArray() : rows)
        {
            var index = row.RowIndex?.Value is { } explicitRow ? (long)explicitRow : previous + 1;
            if (index <= previous || index > CellAddress.LastRow)
                throw new InvalidDataException("Worksheet rows are out of order or out of range.");
            previous = (int)index;
            yield return (row, previous);
        }
    }

    private static IEnumerable<(Cell Element, CellAddress Address)> ReadCells(Row row, int index, bool snapshot = false)
    {
        var previous = 0;
        var cells = row.Elements<Cell>();
        foreach (var cell in snapshot ? cells.ToArray() : cells)
        {
            var address = new CellAddress(index, previous + 1);
            if (cell.CellReference?.Value is { } text)
            {
                var range = ReadRange(text);
                if (range.Start != range.End || text.Contains(':'))
                    throw new InvalidDataException("A worksheet cell has an invalid address.");
                address = range.Start;
            }
            if (address.Row != index || address.Column <= previous || address.Column > CellAddress.LastColumn)
                throw new InvalidDataException("Worksheet cells are out of order or out of range.");
            previous = address.Column;
            yield return (cell, address);
        }
    }

    private static (Columns? Container, List<(Column Element, int Min, int Max)> Columns) ReadColumns(Worksheet sheet)
    {
        var containers = sheet.Elements<Columns>().Take(2).ToArray();
        if (containers.Length > 1)
            throw Unsupported("multiple column formatting sections");
        var container = containers.SingleOrDefault();
        var columns = new List<(Column Element, int Min, int Max)>();
        uint previous = 0;
        foreach (var column in container?.Elements<Column>() ?? [])
        {
            var min = column.Min?.Value ?? 0;
            var max = column.Max?.Value ?? 0;
            if (min <= previous || max < min || max > CellAddress.LastColumn)
                throw Unsupported("overlapping or invalid column formats");
            columns.Add((column, (int)min, (int)max));
            previous = max;
        }
        return (container, columns);
    }

    private static Column CopyColumn(Column? column, int min, int max)
    {
        var copy = column is null ? new Column() : (Column)column.CloneNode(true);
        copy.Min = (uint)min;
        copy.Max = (uint)max;
        return copy;
    }

    private static void WriteColumns(Worksheet sheet, Columns? original, List<Column> columns)
    {
        original?.Remove();
        if (columns.Count > 0)
            sheet.AddChild(new Columns(columns));
    }

    private static void UpdateMergeCount(MergeCells merges)
    {
        if (merges.HasChildren)
            merges.Count = (uint)merges.ChildElements.Count;
        else
            merges.Remove();
    }

    private static InvalidDataException Unsupported(string feature) =>
        new($"Open this workbook in Excel to edit {feature} safely.");

    internal readonly record struct AxisShift(bool Rows, int Index, bool Insert)
    {
        private int Limit => Rows ? CellAddress.LastRow : CellAddress.LastColumn;
        internal int Coordinate(CellAddress address) => Rows ? address.Row : address.Column;

        internal int? MapPoint(int point)
        {
            if (point < Index)
                return point;
            if (!Insert && point == Index)
                return null;
            if (Insert && point == Limit)
                throw Unsupported("cells or references at the end of the worksheet");
            return point + (Insert ? 1 : -1);
        }

        internal (int First, int Last)? Map(int first, int last, bool clipAtGridEdge = false)
        {
            if (last < Index)
                return (first, last);
            if (Insert)
            {
                if (last == Limit && !clipAtGridEdge)
                    throw Unsupported("ranges at the end of the worksheet");
                return first >= Index && first == Limit ? null :
                    (first >= Index ? first + 1 : first, Math.Min(last + 1, Limit));
            }

            if (first == last && first == Index)
                return null;
            return (first > Index ? first - 1 : first, last - 1);
        }

        internal CellRange? Map(CellRange range) => Map(Coordinate(range.Start), Coordinate(range.End)) is { } moved
            ? new CellRange(WithCoordinate(range.Start, moved.First), WithCoordinate(range.End, moved.Last)) : null;

        internal CellAddress WithCoordinate(CellAddress address, int value) =>
            Rows ? address with { Row = value } : address with { Column = value };
    }

    private static string RewriteFormula(string formula, string? context, string target, AxisShift shift,
        bool definedName = false, Action<string?, string>? checkStructured = null)
    {
        if (formula.Length > ExcelFormula.MaxLength)
            throw Unsupported("formulas longer than Excel's formula limit");
        return ExcelFormula.StructuralReferenceToken().Replace(formula, token =>
        {
            if (token.Groups["unsupported"].Success || token.Groups["threeD"].Success)
                throw Unsupported("external, 3-D, or complex range references");
            if (token.Groups["selector"] is { Success: true } selector)
            {
                var table = token.Groups["table"];
                checkStructured?.Invoke(table.Success ? table.Value : null, selector.Value);
                return token.Value;
            }
            if (token.Groups["function"].Success)
            {
                var function = token.Groups["function"].Value.AsSpan();
                function = function[(function.LastIndexOf('.') + 1)..];
                if (function.Equals("INDIRECT", StringComparison.OrdinalIgnoreCase))
                    throw Unsupported("INDIRECT formulas");
                if (function.Equals("HYPERLINK", StringComparison.OrdinalIgnoreCase))
                {
                    // A local jump such as "#Data!A2" looks like ordinary text to the
                    // reference rewriter. Only shift links with a known web destination.
                    var target = formula.AsSpan(token.Index + token.Length + 1).TrimStart();
                    if (!target.StartsWith("\"https://", StringComparison.OrdinalIgnoreCase) &&
                        !target.StartsWith("\"http://", StringComparison.OrdinalIgnoreCase))
                        throw Unsupported("HYPERLINK formulas that may point into the workbook");
                }
                return token.Value;
            }

            var first = token.Groups["first"];
            if (!first.Success)
                return token.Value;
            var qualifier = token.Groups["sheet"];
            var sheet = qualifier.Success ? qualifier.Value : context;
            if (sheet is null)
                throw Unsupported("unqualified workbook defined names");
            if (qualifier.Success && sheet.StartsWith('\''))
                sheet = sheet[1..^1].Replace("''", "'", StringComparison.Ordinal);
            if (sheet.Contains('[') || sheet.Contains(']') || sheet.Contains(':'))
                throw Unsupported("external or 3-D references");
            if (!string.Equals(sheet, target, StringComparison.OrdinalIgnoreCase))
                return token.Value;

            var last = token.Groups["last"];
            if (token.Groups["rows"].Success || token.Groups["columns"].Success)
            {
                if (token.Groups["rows"].Success != shift.Rows ||
                    !TryAxis(first.Value, shift.Rows, out var start) || !TryAxis(last.Value, shift.Rows, out var end))
                    return token.Value;
                if (definedName)
                    CheckNameAnchor(first.Value, last.Value);
                var limit = shift.Rows ? CellAddress.LastRow : CellAddress.LastColumn;
                if (Math.Min(start, end) == 1 && Math.Max(start, end) == limit)
                    return token.Value;
                var moved = MapOrdered(start, end);
                return moved is { } axis
                    ? Format(FormatAxis(first.Value, start, axis.First), FormatAxis(last.Value, end, axis.Last))
                    : "#REF!";
            }

            if (!ExcelPlainTable.TryRange(first.Value, out var startCell))
                return token.Value;
            if (definedName)
                CheckNameAnchor(CellAxis(first.Value), last.Success ? CellAxis(last.Value) : null);
            var firstIndex = shift.Coordinate(startCell.Start);
            if (!last.Success)
                return shift.MapPoint(firstIndex) is { } index
                    ? Format(FormatCell(first.Value, startCell.Start, index))
                    : "#REF!";
            if (!ExcelPlainTable.TryRange(last.Value, out var endCell))
                throw Unsupported("invalid range references");
            var indices = MapOrdered(firstIndex, shift.Coordinate(endCell.Start));
            return indices is { } cells
                ? Format(FormatCell(first.Value, startCell.Start, cells.First), FormatCell(last.Value, endCell.Start, cells.Last))
                : "#REF!";

            (int First, int Last)? MapOrdered(int a, int b)
            {
                if (a <= b)
                    return shift.Map(a, b);
                return shift.Map(b, a) is { } reversed ? (reversed.Last, reversed.First) : null;
            }

            string Format(string startText, string? endText = null)
            {
                var prefix = token.Value[..(first.Index - token.Index)];
                return endText is null ? prefix + startText : prefix + startText + token.Groups["colon"].Value + endText;
            }

            string CellAxis(string address) => shift.Rows ? address[RowStart(address)..] : address[..RowStart(address)];

            static void CheckNameAnchor(string startAxis, string? endAxis)
            {
                if (startAxis[0] != '$' || endAxis is not null && endAxis[0] != '$')
                    throw Unsupported("relative defined names");
            }
        });

        string FormatAxis(string original, int current, int moved) =>
            FormatShiftedAxis(original, current, moved, shift.Rows);

        string FormatCell(string original, CellAddress current, int moved) =>
            FormatShiftedCell(original, current, moved, shift.Rows);
    }

    private static string FormatShiftedAxis(string original, int current, int moved, bool rows)
    {
        if (current == moved)
            return original;
        var axis = rows ? moved.ToString(CultureInfo.InvariantCulture) : ColumnLetters(moved);
        return original[0] == '$' ? "$" + axis : axis;
    }

    private static string FormatShiftedCell(string original, CellAddress current, int moved, bool rows)
    {
        if ((rows ? current.Row : current.Column) == moved)
            return original;
        var separator = RowStart(original);
        return rows
            ? original[..separator] + FormatShiftedAxis(original[separator..], current.Row, moved, true)
            : FormatShiftedAxis(original[..separator], current.Column, moved, false) + original[separator..];
    }

    private static int RowStart(string address)
    {
        var index = address.AsSpan().IndexOfAnyInRange('0', '9');
        return address[index - 1] == '$' ? index - 1 : index;
    }

    private static bool TryAxis(string text, bool rows, out int index)
    {
        var axis = text.TrimStart('$');
        if (rows)
            return int.TryParse(axis, NumberStyles.None, CultureInfo.InvariantCulture, out index) &&
                index is >= 1 and <= CellAddress.LastRow;

        index = 0;
        foreach (var character in axis)
            index = index * 26 + char.ToUpperInvariant(character) - 'A' + 1;
        return index is >= 1 and <= CellAddress.LastColumn;
    }

    private static string ColumnLetters(int column) => new CellAddress(1, column).ToString()[..^1];

    private static void Stamp(Worksheet sheet)
    {
        var name = ExcelWorksheet.StructureRevisionAttribute;
        var prefix = sheet.LookupPrefix(name.NamespaceName);
        if (string.IsNullOrEmpty(prefix))
        {
            prefix = "cbgrid";
            while (!string.IsNullOrEmpty(sheet.LookupNamespace(prefix)))
                prefix += "_";
            sheet.AddNamespaceDeclaration(prefix, name.NamespaceName);
        }

        sheet.MCAttributes ??= new MarkupCompatibilityAttributes();
        var ignorable = sheet.MCAttributes.Ignorable?.Value;
        if (!(ignorable?.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Contains(prefix) ?? false))
            sheet.MCAttributes.Ignorable = string.IsNullOrWhiteSpace(ignorable) ? prefix : ignorable + " " + prefix;

        sheet.SetAttribute(new OpenXmlAttribute(prefix, name.LocalName, name.NamespaceName, Guid.NewGuid().ToString("N")));
    }
}
