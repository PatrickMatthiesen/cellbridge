using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookTables
{
    internal static void ProjectEditableHeaders(ExcelPackage package, IReadOnlyList<ExcelSheet> visible, BrowserSheet[] sheets)
    {
        if (!sheets.Any(sheet => !sheet.ReadOnly && sheet.Layout.Tables?.Any(table => table.Header) == true))
            return;

        var candidates = new List<EditableTableHeaders>();
        try
        {
            if (package.TypedWorkbook() is not { Workbook: { } workbook } book ||
                BrowserWorkbook.ReadValidationEditRanges(package) is not { } validations)
                return;
            var dependencies = new HeaderRenameDependencies(book);
            SharedStringItem[]? shared = null;
            for (var index = 0; index < sheets.Length; index++)
            {
                var sheetId = visible[index].SheetId;
                if (sheets[index] is not { ReadOnly: false, Layout.Tables: { } tables } ||
                    !tables.Any(table => table.Header) ||
                    package.TypedWorksheet(book, sheetId) is not { } sheet)
                    continue;

                var entries = ReadColumnTables(sheet);
                var cells = new SheetCells(sheet);
                var conflicts = ColumnCellConflictRanges(sheet, cells).ToArray();
                foreach (var target in entries)
                {
                    var table = Definition(target.Part);
                    var range = target.Range;
                    var bounds = new BrowserReadOnlyRange(range.Start.Row, range.Start.Column, range.End.Row, range.End.Column);
                    var layoutIndex = Array.FindIndex(tables, layout =>
                        layout.Header && layout.Name == table.DisplayName?.Value && layout.Range == bounds);
                    if (layoutIndex < 0)
                        continue;
                    try
                    {
                        ValidateColumnTarget(workbook, sheet, target, entries.Where(entry => entry != target), validations[sheetId]);
                    }
                    catch (InvalidDataException)
                    {
                        continue;
                    }

                    var binding = new HeaderRenameTable(sheet, target);
                    if (!dependencies.CanRename(binding))
                        continue;
                    var header = new CellRange(range.Start, range.End with { Row = range.Start.Row });
                    var blocked = new bool[Width(header)];
                    foreach (var conflict in conflicts)
                    {
                        if (!ExcelPlainTable.Intersects(header, conflict))
                            continue;
                        var start = Math.Max(header.Start.Column, conflict.Start.Column);
                        var end = Math.Min(header.End.Column, conflict.End.Column);
                        Array.Fill(blocked, true, start - header.Start.Column, end - start + 1);
                    }

                    var addresses = new List<string>();
                    var columnIndex = 0;
                    foreach (var column in table.TableColumns!.Elements<TableColumn>())
                    {
                        var offset = columnIndex++;
                        var address = header.Start with { Column = header.Start.Column + offset };
                        if (blocked[offset] || cells.Find(address) is not { } cell)
                            continue;
                        if (cell.DataType?.Value == CellValues.SharedString)
                            shared ??= book.SharedStringTablePart?.SharedStringTable?.Elements<SharedStringItem>().ToArray() ?? [];
                        if (IsPlainHeader(book, cell, column, shared))
                            addresses.Add(address.ToString());
                    }
                    if (addresses.Count > 0)
                        candidates.Add(new(tables, layoutIndex, addresses.ToArray(), binding));
                }
            }

            if (candidates.Count == 0)
                return;
            // Read each dependency part once, including hidden sheets and native chart and pivot definitions.
            foreach (var (part, node) in TableDependencyNodes(book))
            {
                candidates.RemoveAll(candidate => !dependencies.TryReadFormula(candidate.Binding, part, node, out _));
                if (candidates.Count == 0)
                    return;
            }
        }
        catch (Exception error) when (error is InvalidDataException or IOException or XmlException or ArgumentException or
            InvalidOperationException or FormatException or OverflowException or NotSupportedException or OpenXmlPackageException)
        {
            // Leave rename unavailable when the native parts cannot be checked.
            return;
        }

        foreach (var candidate in candidates)
        {
            package.Charge(64L * candidate.Addresses.Length);
            candidate.Tables[candidate.Index] = candidate.Tables[candidate.Index] with { EditableHeaders = candidate.Addresses };
        }
    }

    private sealed record EditableTableHeaders(BrowserNativeTable[] Tables, int Index, string[] Addresses,
        HeaderRenameTable Binding);

    internal static void ApplyColumnEdit(ExcelPackage package, uint sheetId, WorkbookPart book, WorksheetPart sheet,
        BrowserWorkbookEdit edit, IEnumerable<CellRange> validations)
    {
        var selection = ReadRange(edit.Range);
        if (selection.Start != selection.End || !BrowserWorkbook.Grid.Contains(selection.Start))
            throw new InvalidDataException("Choose one cell inside an Excel table.");

        var tables = edit.Kind == "clearTableColumnFormula" ? ReadTableEntries(sheet) : ReadColumnTables(sheet);
        var targets = tables.Where(entry => entry.Range.Contains(selection.Start)).Take(2).ToArray();
        if (targets.Length != 1)
            throw new InvalidDataException("Choose a cell inside one Excel table.");
        var target = targets[0];
        var table = Definition(target.Part);
        var workbook = book.Workbook ?? throw new InvalidDataException("The workbook has no workbook data.");
        var range = target.Range;
        var totals = table.TotalsRowCount?.Value ?? 0;
        var otherTables = tables.Where(entry => entry != target).ToArray();
        ValidateColumnTarget(workbook, sheet, target, otherTables, validations);

        var cells = new SheetCells(sheet);
        var columns = table.TableColumns!.Elements<TableColumn>().ToArray();
        var selectedColumn = selection.Start.Column - range.Start.Column;
        switch (edit.Kind)
        {
            case "renameTableHeader":
                if (selection.Start.Row != range.Start.Row)
                    throw new InvalidDataException("Choose the table header you want to rename.");
                if (!RenameHeader(book, sheet, target, cells, columns, selectedColumn, edit.Name?.Trim()))
                    return;
                break;
            case "toggleTableTotals":
                ToggleTotals(book, sheet, target, cells, columns, selectedColumn, otherTables, validations);
                break;
            case "setTableColumnFormula":
                var lastDataRow = range.End.Row - (int)totals;
                if (selection.Start.Row == range.Start.Row || selection.Start.Row > lastDataRow)
                    throw new InvalidDataException("Choose a data cell in the calculated column.");
                SetColumnFormula(sheet, target, cells, columns, selectedColumn, lastDataRow, edit.Name?.Trim());
                break;
            case "clearTableColumnFormula":
                ClearColumnFormula(package, sheetId, workbook, sheet, target, cells, columns,
                    selectedColumn, range.End.Row - (int)totals);
                break;
        }

        cells.SaveDimensions();
        BrowserWorkbook.InvalidateCalculation(book, workbook);
    }

    private static TableEntry[] ReadColumnTables(WorksheetPart sheet) =>
        sheet.TableDefinitionParts.Select(part => new TableEntry(part, ReadRange(Definition(part).Reference))).ToArray();

    private static void ValidateColumnTarget(Workbook workbook, WorksheetPart sheet, TableEntry target,
        IEnumerable<TableEntry> otherTables, IEnumerable<CellRange> validations)
    {
        var table = Definition(target.Part);
        var range = target.Range;
        if (!BrowserWorkbook.Grid.Contains(range.End) || target.Part.Parts.Any() || target.Part.ExternalRelationships.Any() ||
            table.HeaderRowCount?.Value == 0 || range.End.Row - range.Start.Row <= (table.TotalsRowCount?.Value ?? 0) ||
            ExcelPlainTable.Read(XElement.Parse(table.OuterXml), int.MaxValue) is null ||
            WorksheetRoot(sheet).GetFirstChild<WorksheetExtensionList>() is not null ||
            workbook.CalculationProperties?.ReferenceMode?.Value == ReferenceModeValues.R1C1)
            throw new InvalidDataException("Open this table in Excel to change its columns or totals row.");
        RejectOverlap(sheet, otherTables, range);
        BrowserWorkbook.RejectValidationOverlap(validations, range);
    }

    [GeneratedRegex(@"_x[0-9a-f]{4}_", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex EncodedHeaderCharacter();

    private static bool RenameHeader(WorkbookPart book, WorksheetPart sheet, TableEntry target, SheetCells cells,
        TableColumn[] columns, int index, string? name)
    {
        if (name is not { Length: > 0 and <= 255 } || name.Any(char.IsControl) ||
            EncodedHeaderCharacter().IsMatch(name) ||
            columns.Where((_, column) => column != index).Any(column =>
                string.Equals(name, column.Name?.Value, StringComparison.OrdinalIgnoreCase)))
            throw new InvalidDataException("Enter a unique table header of 1 to 255 characters.");
        try
        {
            XmlConvert.VerifyXmlChars(name);
        }
        catch (XmlException error)
        {
            throw new InvalidDataException("Enter a table header with valid text characters.", error);
        }

        var address = target.Range.Start with { Column = target.Range.Start.Column + index };
        var cell = cells.Find(address);
        var column = columns[index];
        if (cell is null || !IsPlainHeader(book, cell, column))
            throw new InvalidDataException("Open this header in Excel to rename it safely.");
        if (name == column.Name!.Value)
            return false;

        RejectColumnCellConflicts(sheet, cells, new(address, address));
        RewriteHeaderReferences(book, new HeaderRenameTable(sheet, target), cells, column.Name!.Value!, name);
        column.Name = name;
        cell.CellValue = null;
        cell.DataType = CellValues.InlineString;
        cell.InlineString = new InlineString(new Text(name));
        return true;
    }

    private static bool IsPlainHeader(WorkbookPart book, Cell cell, TableColumn column, SharedStringItem[]? shared = null) =>
        !HasCellMetadata(cell) && cell.ChildElements.Count == 1 && cell.CellFormula is null &&
        cell.GetAttributes().All(attribute => attribute.NamespaceUri.Length == 0 && attribute.LocalName is ("r" or "s" or "t")) &&
        PlainHeaderText(book, cell, shared) == column.Name!.Value;

    private static string? PlainHeaderText(WorkbookPart book, Cell cell, SharedStringItem[]? shared = null) => cell.DataType?.Value switch
    {
        var type when type == CellValues.InlineString && cell.InlineString?.ChildElements is [Text text] => text.Text,
        var type when type == CellValues.String => cell.CellValue?.Text,
        var type when type == CellValues.SharedString &&
            int.TryParse(cell.CellValue?.Text, NumberStyles.None, CultureInfo.InvariantCulture, out var item) &&
            (shared is null ? book.SharedStringTablePart?.SharedStringTable?.Elements<SharedStringItem>().ElementAtOrDefault(item) :
                shared.ElementAtOrDefault(item))?.ChildElements is [Text text] => text.Text,
        _ => null
    };

    private static void ToggleTotals(WorkbookPart book, WorksheetPart sheet, TableEntry target, SheetCells cells,
        TableColumn[] columns, int selectedColumn, TableEntry[] otherTables, IEnumerable<CellRange> validations)
    {
        var table = Definition(target.Part);
        var range = target.Range;
        var visible = table.TotalsRowCount?.Value == 1;
        var row = range.End.Row + (visible ? 0 : 1);
        var totalRange = new CellRange(range.Start with { Row = row }, range.End with { Row = row });
        if (!BrowserWorkbook.Grid.Contains(totalRange.End))
            throw new InvalidDataException("The totals row would fall outside the browser grid.");
        if (!visible)
            BrowserWorkbook.RejectValidationOverlap(validations, totalRange);
        RejectOverlap(sheet, otherTables, totalRange);
        RejectColumnCellConflicts(sheet, cells, totalRange);

        for (var index = 0; index < columns.Length; index++)
        {
            var column = columns[index];
            var cell = cells.Find(new(row, range.Start.Column + index));
            if ((HasTotalsDefinition(column) || !IsBlankTableCell(cell)) &&
                (!visible || !IsSupportedTotal(book, table, column, cell)))
                throw new InvalidDataException("The totals row overlaps existing data or has totals that must be edited in Excel.");
        }

        RejectTableColumnDependencies(book, sheet, target, totalRange);
        if (visible)
        {
            for (var index = 0; index < columns.Length; index++)
            {
                var column = columns[index];
                if (HasTotalsDefinition(column))
                    WriteTableFormula(cells.Find(new(row, range.Start.Column + index))!, null);
                column.TotalsRowLabel = null;
                column.TotalsRowFunction = null;
                column.TotalsRowFormula = null;
            }
        }
        else
        {
            var column = columns[selectedColumn];
            var formula = "SUM(" + TableColumnReference(column) + ")";
            column.TotalsRowFunction = TotalsRowFunctionValues.Custom;
            column.TotalsRowFormula = new TotalsRowFormula(formula);
            WriteTableFormula(cells.GetOrCreate(new(row, range.Start.Column + selectedColumn)), formula);
        }

        table.TotalsRowCount = visible ? null : 1U;
        table.TotalsRowShown = !visible;
        table.Reference = new CellRange(range.Start, range.End with { Row = row - (visible ? 1 : 0) }).ToString();
        // The data and header coordinates are unchanged, so the existing filter range stays valid.
    }

    private static bool HasTotalsDefinition(TableColumn column) =>
        column.TotalsRowLabel is not null || column.TotalsRowFormula is not null ||
        column.TotalsRowFunction?.Value is { } function && function != TotalsRowFunctionValues.None;

    private static bool IsSupportedTotal(WorkbookPart book, Table table, TableColumn column, Cell? cell)
    {
        if (cell is null || HasCellMetadata(cell))
            return false;
        var function = column.TotalsRowFunction?.Value;
        if (column.TotalsRowLabel?.Value is { } label)
            return (function is null || function == TotalsRowFunctionValues.None) && column.TotalsRowFormula is null &&
                cell.CellFormula is null && PlainHeaderText(book, cell) == label;
        if (cell.InlineString is not null || !IsNormalTableFormula(cell.CellFormula))
            return false;
        var reference = TableColumnReference(column);
        var actual = cell.CellFormula!.Text;
        if (function == TotalsRowFunctionValues.Sum && column.TotalsRowFormula is null)
            return string.Equals(actual, "SUBTOTAL(109," + reference + ")", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(actual, "SUBTOTAL(109," + table.DisplayName!.Value + reference + ")", StringComparison.OrdinalIgnoreCase);
        var sum = "SUM(" + reference + ")";
        return function == TotalsRowFunctionValues.Custom &&
            string.Equals(column.TotalsRowFormula?.Text, sum, StringComparison.OrdinalIgnoreCase) &&
            string.Equals(actual, sum, StringComparison.OrdinalIgnoreCase);
    }

    private static string TableColumnReference(TableColumn column) => TableColumnReference(column.Name!.Value!);

    [GeneratedRegex(@"[\[\]#@']")]
    private static partial Regex StructuredReferenceEscape();

    private static string TableColumnReference(string name) => "[" +
        StructuredReferenceEscape().Replace(name, "'$0") + "]";

    private static void SetColumnFormula(WorksheetPart sheet, TableEntry target, SheetCells cells, TableColumn[] columns,
        int index, int lastDataRow, string? formula)
    {
        var table = Definition(target.Part);
        var column = columns[index];
        if (formula is not { Length: > 1 } || formula[0] != '=' ||
            BrowserFormula.ReadCalculatedColumn(formula[1..], table.DisplayName!.Value!) is not { } parsed)
            throw new InvalidDataException("Enter a formula using arithmetic and columns in this row, such as =[@Price]*[@Quantity].");

        var data = TableColumnDataRange(target, index, lastDataRow);
        if ((long)(lastDataRow - data.Start.Row + 1) * parsed.Stored.Length > 1_000_000)
            throw new InvalidDataException("Choose a shorter formula for this table.");
        RejectColumnCellConflicts(sheet, cells, data);
        RequirePlainColumnInputs(target, cells, columns, index, lastDataRow, parsed.Headers);

        var original = column.CalculatedColumnFormula?.Text;
        foreach (var address in data.Enumerate(BrowserWorkbook.Grid.End.Row))
        {
            var cell = cells.Find(address);
            if (original is null ? !IsBlankTableCell(cell) :
                cell is null || HasCellMetadata(cell) || cell.InlineString is not null ||
                !IsNormalTableFormula(cell.CellFormula) ||
                !string.Equals(cell.CellFormula!.Text, original, StringComparison.Ordinal))
                throw new InvalidDataException("Clear existing values or formula overrides before applying the calculated column.");
        }

        column.CalculatedColumnFormula = new CalculatedColumnFormula(parsed.Stored);
        foreach (var address in data.Enumerate(BrowserWorkbook.Grid.End.Row))
            WriteTableFormula(cells.GetOrCreate(address), parsed.Stored);
    }

    private static CellRange TableColumnDataRange(TableEntry target, int index, int lastDataRow)
    {
        var column = target.Range.Start.Column + index;
        return new(new(target.Range.Start.Row + 1, column), new(lastDataRow, column));
    }

    private static void RequirePlainColumnInputs(TableEntry target, SheetCells cells, TableColumn[] columns, int index,
        int lastDataRow, string[] headers, bool checkMetadata = false)
    {
        foreach (var header in headers)
        {
            var sourceIndex = Array.FindIndex(columns, candidate =>
                string.Equals(header, ExcelPackage.DecodeString(candidate.Name!.Value!), StringComparison.OrdinalIgnoreCase));
            if (sourceIndex < 0 || sourceIndex == index || columns[sourceIndex].CalculatedColumnFormula is not null)
                throw BrowserWorkbook.InputError("Use existing input columns from this table in the calculation.");
            var input = TableColumnDataRange(target, sourceIndex, lastDataRow);
            if (cells.Entries.Any(entry => entry.Value.CellFormula is { } existing &&
                    (input.Contains(entry.Key) || existing.Reference?.Value is { } reference &&
                        ExcelPlainTable.Intersects(input, ReadRange(reference))) ||
                    checkMetadata && input.Contains(entry.Key) && HasCellMetadata(entry.Value)))
                throw BrowserWorkbook.InputError("Use table columns with plain input values in the calculation.");
        }
    }

    private static void RejectColumnCellConflicts(WorksheetPart sheet, SheetCells cells, CellRange range)
    {
        if (ColumnCellConflictRanges(sheet, cells).Any(conflict => ExcelPlainTable.Intersects(range, conflict)))
            throw new InvalidDataException("Choose table cells without hyperlinks or shared and array formulas.");
    }

    private static IEnumerable<CellRange> ColumnCellConflictRanges(WorksheetPart sheet, SheetCells cells)
    {
        var worksheet = WorksheetRoot(sheet);
        foreach (var link in worksheet.Descendants<Hyperlink>())
            yield return ReadRange(link.Reference);
        foreach (var entry in cells.Entries)
            if (entry.Value.CellFormula?.Reference?.Value is { } reference)
                yield return ReadRange(reference);
    }

    private static bool HasHeaderDefinitionDependencies(Table table, Regex names)
    {
        return table.TableColumns!.Elements<TableColumn>().Any(column =>
            UsesColumnFormula(column.CalculatedColumnFormula?.Text) || UsesColumnFormula(column.TotalsRowFormula?.Text));

        bool UsesColumnFormula(string? formula) => formula is not null &&
            (formula.Contains('[') || names.IsMatch(formula) || formula.Contains("INDIRECT(", StringComparison.OrdinalIgnoreCase));
    }

    private static InvalidDataException ColumnDependencyError() =>
        new("Open this table in Excel to change it while formulas or objects depend on its structure.");

    private static void RejectTableColumnDependencies(WorkbookPart book, WorksheetPart sheet, TableEntry target,
        CellRange totalsRow)
    {
        var table = Definition(target.Part);
        var displayName = table.DisplayName!.Value!;
        if (table.TableColumns!.Elements<TableColumn>().Any(column =>
                column.CalculatedColumnFormula?.Text is { } formula && formula.Contains('[') &&
                BrowserFormula.ReadCalculatedColumn(formula, displayName) is null) ||
            HasTableDependencies(book, sheet, target, CanKeepFormula))
            throw ColumnDependencyError();

        bool CanKeepFormula(XElement node) => node.Name.LocalName == "f" && node.Parent is { Name.LocalName: "c" } parent &&
            ExcelPlainTable.TryRange((string?)parent.Attribute("r"), out var cell) &&
            (totalsRow.Contains(cell.Start) ||
                target.Range.Contains(cell.Start) && BrowserFormula.ReadCalculatedColumn(node.Value, displayName) is not null);
    }

    private static bool IsNormalTableFormula(CellFormula? formula) => formula is not null &&
        (formula.FormulaType is null || formula.FormulaType.Value == CellFormulaValues.Normal) &&
        formula.Reference is null && formula.SharedIndex is null;

    private static bool HasCellMetadata(Cell cell) => cell.CellMetaIndex is not null || cell.ValueMetaIndex is not null ||
        cell.ChildElements.Any(child => child is not (CellValue or CellFormula or InlineString));

    private static bool IsBlankTableCell(Cell? cell) => cell is null || !HasCellMetadata(cell) &&
        cell.CellFormula is null && cell.CellValue is null && cell.InlineString is null;

    private static void WriteTableFormula(Cell cell, string? formula)
    {
        cell.CellValue = null;
        cell.InlineString = null;
        cell.DataType = null;
        cell.CellFormula = formula is null ? null : new CellFormula(formula);
    }
}

internal static partial class BrowserFormula
{
    internal static (string Stored, string[] Headers)? ReadCalculatedColumn(string text, string table)
    {
        if (text.Length is 0 or > MaxStoredFormulaLength || text[0] == '=')
            return null;
        var headers = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        try
        {
            var parser = new Parser(text);
            if (!Visit(parser.Parse()) || headers.Count == 0 || text.Length - parser.ThisRowStorageOverhead > MaxFormulaLength ||
                StoreTableSelectors(text) is not { } stored)
                return null;
            return (stored, headers.ToArray());
        }
        catch (InvalidFormulaException)
        {
            return null;
        }

        bool Visit(Expression expression) => expression switch
        {
            Constant number => number.Value.Type == ExcelCellType.Number,
            Unary unary => Visit(unary.Operand),
            Binary { Operator: Operator.Add or Operator.Subtract or Operator.Multiply or Operator.Divide or Operator.Power } binary =>
                Visit(binary.Left) && Visit(binary.Right),
            StructuredReference { Section: TableSection.ThisRow, FirstColumn: { } header, LastColumn: null } reference
                when reference.Table is null || string.Equals(reference.Table, table, StringComparison.OrdinalIgnoreCase) =>
                Track(header),
            _ => false
        };

        bool Track(string header)
        {
            headers.Add(header);
            return true;
        }
    }
}
