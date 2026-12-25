using System.Globalization;
using System.Text;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookStructure
{
    private sealed record TableShift(string Sheet, Table Definition, CellRange Original, CellRange Moved,
        TableColumn[] Columns, int Headers, int Totals, int EditedColumn, bool EditsDataRows)
    {
        internal int FirstDataRow => Original.Start.Row + Headers;
    }

    private static List<TableShift> ReadTableShifts(List<(WorksheetPart Part, string Name)> sheets,
        WorksheetPart target, AxisShift shift)
    {
        var tables = new List<TableShift>();
        foreach (var (part, name) in sheets)
        foreach (var tablePart in part.TableDefinitionParts)
        {
            var table = tablePart.Table ?? throw Unsupported("a missing table definition");
            var parsed = ExcelPlainTable.Read(XElement.Parse(table.OuterXml), int.MaxValue);
            if (parsed is null || tablePart.GetParentParts().Take(2).Count() != 1 ||
                tablePart.Parts.Any() || tablePart.ExternalRelationships.Any() ||
                tablePart.HyperlinkRelationships.Any() || tablePart.DataPartReferenceRelationships.Any())
                throw Unsupported("complex table dependencies");

            var range = parsed.Range;
            var headers = (int)(table.HeaderRowCount?.Value ?? 1);
            var totals = (int)(table.TotalsRowCount?.Value ?? 0);
            var first = shift.Coordinate(range.Start);
            var last = shift.Coordinate(range.End);
            var intersects = part == target && shift.Index <= last &&
                (shift.Insert ? shift.Index > first : shift.Index >= first);
            if (intersects && shift.Rows && (shift.Index < first + headers ||
                shift.Index > last - totals + (shift.Insert ? 1 : 0) ||
                !shift.Insert && last - first + 1 <= headers + totals + 1))
                throw Unsupported("table headers, totals, or the last data row");
            if (intersects && !shift.Rows && !shift.Insert && first == last)
                throw Unsupported("the last column of a table");

            var moved = part == target ? shift.Map(range) ?? throw Unsupported("removing a table") : range;
            var columns = table.TableColumns!.Elements<TableColumn>().ToArray();
            tables.Add(new(name, table, range, moved, columns, headers, totals,
                intersects && !shift.Rows ? shift.Index - first : -1, intersects && shift.Rows));
        }
        return tables;
    }

    private sealed class DeletedTableColumns
    {
        private readonly Dictionary<string, string> _named = new(StringComparer.OrdinalIgnoreCase);
        private readonly List<(CellRange Range, string Column)> _local = [];

        internal DeletedTableColumns(List<TableShift> tables, AxisShift shift)
        {
            if (shift.Insert || shift.Rows)
                return;
            foreach (var table in tables.Where(table => table.EditedColumn >= 0))
            {
                var name = ExcelPackage.DecodeString(table.Columns[table.EditedColumn].Name!.Value!);
                var displayName = table.Definition.DisplayName!.Value!;
                Add(displayName, name);
                if (table.Definition.Name?.Value is { Length: > 0 } internalName &&
                    !string.Equals(internalName, displayName, StringComparison.OrdinalIgnoreCase))
                    Add(internalName, name);
                _local.Add((table.Original, name));
            }

            void Add(string table, string column)
            {
                if (!_named.TryAdd(table, column))
                    throw Unsupported("ambiguous table names");
            }
        }

        internal void Check(string? table, string selector, bool editedSheet, CellAddress? address)
        {
            if (table is not null)
            {
                if (_named.TryGetValue(table, out var column))
                    CheckSelector(selector, column);
            }
            else if (address is { } cell)
            {
                if (editedSheet)
                    foreach (var (range, name) in _local)
                        if (range.Contains(cell))
                            CheckSelector(selector, name);
            }
            else if (_local.Count != 0)
            {
                // A defined name can be evaluated from inside a table.
                foreach (var (_, name) in _local)
                    CheckSelector(selector, name);
            }
        }

        internal void Check(string? table, string selector) => Check(table, selector, false, null);

        private static void CheckSelector(string selector, string column)
        {
            if (BrowserFormula.ReadStructureSelector(selector) is not { } parsed)
                throw Unsupported("columns with unsupported structured references");
            if (string.Equals(parsed.First, column, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(parsed.Last, column, StringComparison.OrdinalIgnoreCase))
                throw Unsupported($"the table column '{column}' while a formula refers to it");
        }
    }

    private static List<(CellAddress Address, Cell Cell)> ShiftTables(List<TableShift> tables, string target,
        AxisShift shift, DeletedTableColumns deletedColumns)
    {
        var newCells = new List<(CellAddress Address, Cell Cell)>();
        long formulaBytes = 0;
        foreach (var table in tables)
        {
            var definition = table.Definition;
            var columns = definition.TableColumns!;
            var editedColumn = table.EditedColumn;
            if (editedColumn >= 0)
            {
                if (shift.Insert)
                {
                    var column = InsertTableColumn(table);
                    if (table.Headers != 0)
                    {
                        var address = new CellAddress(table.Moved.Start.Row, shift.Index);
                        newCells.Add((address, new Cell(new InlineString(new Text(column.Name!.Value!)))
                            { DataType = CellValues.InlineString }));
                    }
                }
                else
                {
                    table.Columns[editedColumn].Remove();
                }
                columns.Count = (uint)columns.ChildElements.Count;
            }

            for (var index = 0; index < table.Columns.Length; index++)
            {
                if (!shift.Insert && index == editedColumn)
                    continue;
                var column = table.Columns[index];
                if (column.CalculatedColumnFormula is { } calculated)
                {
                    var origin = new CellAddress(table.FirstDataRow, table.Original.Start.Column + index);
                    var template = calculated.Text;
                    if (table.EditsDataRows && shift.Insert)
                    {
                        // Copy the template as if it were a formula on the adjacent existing row.
                        // If the insertion is immediately before totals, use the preceding data row.
                        var source = origin with { Row = Math.Min(shift.Index, table.Original.End.Row - table.Totals) };
                        if (source.Row < origin.Row)
                            throw Unsupported("inserting into an empty calculated table");
                        var moved = source with { Row = shift.MapPoint(source.Row)!.Value };
                        var destination = source with { Row = shift.Index };
                        var adjacent = source == origin ? template : TranslateRelativeFormula(template, origin, source);
                        var inserted = TranslateRelativeFormula(Rewrite(adjacent), moved, destination);
                        if (inserted.Length > ExcelFormula.MaxLength)
                            throw Unsupported("calculated formulas longer than Excel's formula limit");
                        formulaBytes += inserted.Length * sizeof(char);
                        if (formulaBytes > BrowserWorkbook.Limits.MaxPartBytes)
                            throw Unsupported("inserting too many calculated column formulas");
                        newCells.Add((destination, new Cell(new CellFormula(inserted))));
                        calculated.Text = destination.Row == origin.Row ? inserted : Rewrite(template);
                    }
                    else
                    {
                        if (table.EditsDataRows && shift.Index == origin.Row)
                            template = TranslateRelativeFormula(template, origin, origin with { Row = origin.Row + 1 });
                        calculated.Text = Rewrite(template);
                    }
                }
                if (column.TotalsRowFormula is { } total)
                    total.Text = Rewrite(total.Text);
            }

            if (table.Moved != table.Original)
            {
                definition.Reference = table.Moved.ToString();
                if (definition.AutoFilter is { } filter)
                    filter.Reference = new CellRange(table.Moved.Start,
                        table.Moved.End with { Row = table.Moved.End.Row - table.Totals }).ToString();
            }

            string Rewrite(string formula) => RewriteFormula(formula, table.Sheet, target, shift,
                checkStructured: (name, selector) => deletedColumns.Check(name ?? definition.DisplayName!.Value!, selector));
        }
        return newCells;
    }

    private static TableColumn InsertTableColumn(TableShift table)
    {
        var names = table.Columns.Select(column => ExcelPackage.DecodeString(column.Name!.Value!))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        var index = 1;
        string name;
        do
        {
            name = "Column" + index.ToString(CultureInfo.InvariantCulture);
            index++;
        } while (names.Contains(name));

        var lastId = table.Columns.Max(column => column.Id!.Value);
        if (lastId == uint.MaxValue)
            throw Unsupported("a table with the maximum column ID");
        var inserted = new TableColumn { Id = lastId + 1, Name = name };
        table.Definition.TableColumns!.InsertBefore(inserted, table.Columns[table.EditedColumn]);
        return inserted;
    }

    private static void AddShiftedTableCells(Worksheet sheet, List<(CellAddress Address, Cell Cell)> cells)
    {
        if (cells.Count == 0)
            return;
        var data = Data(sheet);
        using var rows = ReadRows(data).GetEnumerator();
        var hasRow = rows.MoveNext();
        foreach (var group in cells.OrderBy(item => item.Address.Row).ThenBy(item => item.Address.Column)
                     .GroupBy(item => item.Address.Row))
        {
            var index = group.Key;
            while (hasRow && rows.Current.Index < index)
                hasRow = rows.MoveNext();
            var row = hasRow && rows.Current.Index == index ? rows.Current.Element : new Row { RowIndex = (uint)index };
            if (row.Parent is null)
                data.InsertBefore(row, hasRow ? rows.Current.Element : null);

            using var existing = ReadCells(row, index).GetEnumerator();
            var hasCell = existing.MoveNext();
            var lastColumn = 0;
            foreach (var (address, cell) in group)
            {
                while (hasCell && existing.Current.Address.Column < address.Column)
                    hasCell = existing.MoveNext();
                if (hasCell && existing.Current.Address == address || lastColumn == address.Column)
                    throw Unsupported("overlapping table cells");
                cell.CellReference = address.ToString();
                row.InsertBefore(cell, hasCell ? existing.Current.Element : null);
                lastColumn = address.Column;
            }
            row.Spans = null;
        }
        if (Encoding.UTF8.GetByteCount(sheet.OuterXml) > BrowserWorkbook.Limits.MaxPartBytes)
            throw Unsupported("table edits that exceed the browser worksheet size limit");
    }
}

internal static partial class BrowserFormula
{
    internal static (string? First, string? Last)? ReadStructureSelector(string selector)
    {
        if (selector == "[]")
            return (null, null);
        try
        {
            var parser = new Parser(selector);
            return parser.Parse() is StructuredReference reference ? (reference.FirstColumn, reference.LastColumn) : null;
        }
        catch (InvalidFormulaException)
        {
            return null;
        }
    }
}
