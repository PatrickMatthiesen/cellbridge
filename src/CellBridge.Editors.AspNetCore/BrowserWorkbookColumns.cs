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
    internal static void ApplyColumnEdit(WorkbookPart book, WorksheetPart sheet, BrowserWorkbookEdit edit)
    {
        var selection = ReadRange(edit.Range);
        if (selection.Start != selection.End || !BrowserWorkbook.Grid.Contains(selection.Start))
            throw new InvalidDataException("Choose one cell inside an Excel table.");

        var tables = sheet.TableDefinitionParts.Select(part => new TableEntry(part, ReadRange(Definition(part).Reference))).ToArray();
        var targets = tables.Where(entry => entry.Range.Contains(selection.Start)).Take(2).ToArray();
        if (targets.Length != 1)
            throw new InvalidDataException("Choose a cell inside one Excel table.");
        var target = targets[0];
        var table = Definition(target.Part);
        var workbook = book.Workbook ?? throw new InvalidDataException("The workbook has no workbook data.");
        var range = target.Range;
        var totals = table.TotalsRowCount?.Value ?? 0;
        if (!BrowserWorkbook.Grid.Contains(range.End) || target.Part.Parts.Any() ||
            table.HeaderRowCount?.Value == 0 || range.End.Row - range.Start.Row <= totals ||
            ExcelPlainTable.Read(XElement.Parse(table.OuterXml), int.MaxValue) is null ||
            WorksheetRoot(sheet).GetFirstChild<WorksheetExtensionList>() is not null ||
            workbook.CalculationProperties?.ReferenceMode?.Value == ReferenceModeValues.R1C1)
            throw new InvalidDataException("Open this table in Excel to change its columns or totals row.");
        var otherTables = tables.Where(entry => entry != target).ToArray();
        RejectOverlap(sheet, otherTables, range);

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
                ToggleTotals(book, sheet, target, cells, columns, selectedColumn, otherTables);
                break;
            case "setTableColumnFormula":
                var lastDataRow = range.End.Row - (int)totals;
                if (selection.Start.Row == range.Start.Row || selection.Start.Row > lastDataRow)
                    throw new InvalidDataException("Choose a data cell in the calculated column.");
                SetColumnFormula(sheet, target, cells, columns, selectedColumn, lastDataRow, edit.Name?.Trim());
                break;
        }

        cells.SaveDimensions();
        BrowserWorkbook.InvalidateCalculation(book, workbook);
    }

    private static bool RenameHeader(WorkbookPart book, WorksheetPart sheet, TableEntry target, SheetCells cells,
        TableColumn[] columns, int index, string? name)
    {
        if (name is not { Length: > 0 and <= 255 } || name.Any(char.IsControl) ||
            Regex.IsMatch(name, @"_x[0-9a-f]{4}_", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant) ||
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
        if (cell is null || HasCellMetadata(cell) || cell.CellFormula is not null ||
            PlainHeaderText(book, cell) != column.Name!.Value)
            throw new InvalidDataException("Open this header in Excel to rename it safely.");
        if (name == column.Name.Value)
            return false;

        RejectColumnCellConflicts(sheet, cells, new(address, address));
        RejectTableColumnDependencies(book, sheet, target, totalsRow: null);
        column.Name = name;
        cell.CellValue = null;
        cell.DataType = CellValues.InlineString;
        cell.InlineString = new InlineString(new Text(name));
        return true;
    }

    private static string? PlainHeaderText(WorkbookPart book, Cell cell) => cell.DataType?.Value switch
    {
        var type when type == CellValues.InlineString && cell.InlineString?.ChildElements is [Text text] => text.Text,
        var type when type == CellValues.String => cell.CellValue?.Text,
        var type when type == CellValues.SharedString &&
            int.TryParse(cell.CellValue?.Text, NumberStyles.None, CultureInfo.InvariantCulture, out var item) &&
            book.SharedStringTablePart?.SharedStringTable?.Elements<SharedStringItem>().ElementAtOrDefault(item)
                ?.ChildElements is [Text text] => text.Text,
        _ => null
    };

    private static void ToggleTotals(WorkbookPart book, WorksheetPart sheet, TableEntry target, SheetCells cells,
        TableColumn[] columns, int selectedColumn, TableEntry[] otherTables)
    {
        var table = Definition(target.Part);
        var range = target.Range;
        var visible = table.TotalsRowCount?.Value == 1;
        var row = range.End.Row + (visible ? 0 : 1);
        var totalRange = new CellRange(range.Start with { Row = row }, range.End with { Row = row });
        if (!BrowserWorkbook.Grid.Contains(totalRange.End))
            throw new InvalidDataException("The totals row would fall outside the browser grid.");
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

    private static string TableColumnReference(TableColumn column) => "[" +
        Regex.Replace(column.Name!.Value!, @"[\[\]#@']", "'$0") + "]";

    private static void SetColumnFormula(WorksheetPart sheet, TableEntry target, SheetCells cells, TableColumn[] columns,
        int index, int lastDataRow, string? formula)
    {
        var table = Definition(target.Part);
        var column = columns[index];
        if (formula is not { Length: > 1 } || formula[0] != '=' ||
            BrowserFormula.ReadCalculatedColumn(formula[1..], table.DisplayName!.Value!) is not { } parsed)
            throw new InvalidDataException("Enter a formula using arithmetic and columns in this row, such as =[@Price]*[@Quantity].");

        var columnNumber = target.Range.Start.Column + index;
        var data = new CellRange(new(target.Range.Start.Row + 1, columnNumber), new(lastDataRow, columnNumber));
        if ((long)(lastDataRow - data.Start.Row + 1) * parsed.Stored.Length > 1_000_000)
            throw new InvalidDataException("Choose a shorter formula for this table.");
        RejectColumnCellConflicts(sheet, cells, data);
        foreach (var header in parsed.Headers)
        {
            var sourceIndex = Array.FindIndex(columns, candidate =>
                string.Equals(header, candidate.Name?.Value, StringComparison.OrdinalIgnoreCase));
            if (sourceIndex < 0 || sourceIndex == index || columns[sourceIndex].CalculatedColumnFormula is not null)
                throw new InvalidDataException("Use existing input columns from this table in the calculation.");
            var source = target.Range.Start.Column + sourceIndex;
            var input = new CellRange(data.Start with { Column = source }, data.End with { Column = source });
            if (cells.Entries.Any(entry => entry.Value.CellFormula is { } existing &&
                    (input.Contains(entry.Key) || existing.Reference?.Value is { } reference &&
                        ExcelPlainTable.Intersects(input, ReadRange(reference)))))
                throw new InvalidDataException("Use table columns with plain input values in the calculation.");
        }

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

    private static void RejectColumnCellConflicts(WorksheetPart sheet, SheetCells cells, CellRange range)
    {
        var worksheet = WorksheetRoot(sheet);
        if (worksheet.Descendants<Hyperlink>().Any(link =>
                ExcelPlainTable.Intersects(range, ReadRange(link.Reference))) ||
            worksheet.Descendants<DataValidation>().Any(validation =>
                (validation.SequenceOfReferences?.InnerText ?? "").Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)
                .Any(reference => ExcelPlainTable.Intersects(range, ReadRange(reference)))) ||
            cells.Entries.Any(entry => entry.Value.CellFormula?.Reference?.Value is { } reference &&
                ExcelPlainTable.Intersects(range, ReadRange(reference))))
            throw new InvalidDataException("Choose table cells without hyperlinks, validation rules, or shared and array formulas.");
    }

    private static void RejectTableColumnDependencies(WorkbookPart book, WorksheetPart sheet, TableEntry target,
        CellRange? totalsRow)
    {
        var table = Definition(target.Part);
        var displayName = table.DisplayName!.Value!;
        if (table.TableColumns!.Elements<TableColumn>().Any(column =>
                column.CalculatedColumnFormula?.Text is { } formula && formula.Contains('[') &&
                (totalsRow is null || BrowserFormula.ReadCalculatedColumn(formula, displayName) is null)) ||
            HasTableDependencies(book, sheet, target, totalsRow is null ? null : CanKeepFormula))
            throw new InvalidDataException("Open this table in Excel to change it while formulas or objects depend on its structure.");

        bool CanKeepFormula(XElement node) => totalsRow is { } total &&
            node.Name.LocalName == "f" && node.Parent is { Name.LocalName: "c" } parent &&
            ExcelPlainTable.TryRange((string?)parent.Attribute("r"), out var cell) &&
            (total.Contains(cell.Start) ||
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
