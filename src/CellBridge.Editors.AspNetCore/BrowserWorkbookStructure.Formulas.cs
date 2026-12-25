using System.Text;
using CellBridge.Client.Excel;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookStructure
{
    private static void PrepareSpecialFormulas(Worksheet sheet, bool editedSheet, AxisShift shift,
        Func<string, CellAddress, string> rewrite, ref long formulaExpansionBudget)
    {
        var masters = new Dictionary<uint, (CellRange Range, CellAddress Address, string Text)>();
        var shared = new List<(CellFormula Formula, CellAddress Address, uint Index)>();
        CellRange?[]? activeArrays = null;
        var arrayEnds = new PriorityQueue<CellRange, int>();
        var remainingArrayColumns = BrowserWorkbook.Limits.MaxPartBytes;

        foreach (var (row, index) in ReadRows(Data(sheet)))
        {
            while (arrayEnds.TryPeek(out var expired, out var end) && end < index)
            {
                arrayEnds.Dequeue();
                Array.Clear(activeArrays!, expired.Start.Column, expired.End.Column - expired.Start.Column + 1);
            }

            foreach (var (cell, address) in ReadCells(row, index))
            {
                var formula = cell.CellFormula;
                if (activeArrays?[address.Column] is not null)
                {
                    if (formula is not null)
                        throw Unsupported("overlapping array formulas or formulas inside an array result");
                    ClearArrayResult(cell);
                }
                else if (formula?.FormulaType?.Value == CellFormulaValues.Array)
                {
                    if (formula.GetAttributes().Any(attribute => attribute.NamespaceUri.Length != 0 ||
                            attribute.LocalName is not ("t" or "ref" or "ca" or "aca")) ||
                        formula.Text.Length == 0 || !ExcelPlainTable.TryRange(formula.Reference?.Value, out var range) ||
                        range.Start != address)
                        throw Unsupported("array formulas with unsupported metadata or ranges");

                    // Track the array's columns until its last row without visiting empty cells in its range.
                    activeArrays ??= new CellRange?[CellAddress.LastColumn + 1];
                    var width = range.End.Column - range.Start.Column + 1;
                    remainingArrayColumns -= width;
                    if (remainingArrayColumns < 0)
                        throw Unsupported("a worksheet with too many array formula ranges");
                    for (var column = range.Start.Column; column <= range.End.Column; column++)
                    {
                        if (activeArrays[column] is not null)
                            throw Unsupported("overlapping array formulas");
                        activeArrays[column] = range;
                    }
                    arrayEnds.Enqueue(range, range.End.Row);

                    if (editedSheet)
                    {
                        var first = shift.Coordinate(range.Start);
                        var last = shift.Coordinate(range.End);
                        if (shift.Index <= last && (shift.Insert ? shift.Index > first : shift.Index >= first))
                            throw Unsupported("an edit through a legacy array formula");
                        if (shift.Map(range) is { } moved && moved != range)
                            formula.Reference = moved.ToString();
                    }
                    formula.Text = rewrite(formula.Text, address);
                    ClearArrayResult(cell);
                }
                else if (formula?.FormulaType?.Value == CellFormulaValues.Shared)
                {
                    if (cell.CellMetaIndex is not null || cell.ValueMetaIndex is not null ||
                        formula.GetAttributes().Any(attribute => attribute.NamespaceUri.Length != 0 ||
                            attribute.LocalName is not ("t" or "ref" or "si" or "ca")) ||
                        formula.SharedIndex?.Value is not { } sharedIndex)
                        throw Unsupported("shared formulas with unsupported metadata");
                    if (formula.Reference?.Value is { } reference &&
                        (!ExcelPlainTable.TryRange(reference, out var range) || !range.Contains(address) ||
                         string.IsNullOrWhiteSpace(formula.Text) ||
                         !masters.TryAdd(sharedIndex, (range, address, formula.Text))))
                        throw Unsupported("invalid shared formula masters");
                    shared.Add((formula, address, sharedIndex));
                }
            }
        }

        if (shared.Count == 0)
            return;

        var partBudget = BrowserWorkbook.Limits.MaxPartBytes - Encoding.UTF8.GetByteCount(sheet.OuterXml);
        foreach (var (formula, address, index) in shared)
        {
            if (!masters.TryGetValue(index, out var master) || !master.Range.Contains(address) ||
                (master.Address != address && formula.Text.Length != 0))
                throw Unsupported("shared formulas with missing masters or invalid followers");

            var oldSize = Encoding.UTF8.GetByteCount(formula.OuterXml);
            if (!editedSheet || shift.Insert || shift.Coordinate(address) != shift.Index)
                formula.Text = master.Address == address ? master.Text : TranslateRelativeFormula(master.Text, master.Address, address);
            formula.FormulaType = null;
            formula.Reference = null;
            formula.SharedIndex = null;
            var growth = Math.Max(0, Encoding.UTF8.GetByteCount(formula.OuterXml) - oldSize);
            partBudget -= growth;
            formulaExpansionBudget -= growth;
            if (partBudget < 0 || formulaExpansionBudget < 0)
                throw Unsupported("shared formulas that exceed the browser workbook size limit when expanded");
        }
    }

    private static void ClearArrayResult(Cell cell)
    {
        if (cell.CellMetaIndex is not null || cell.ValueMetaIndex is not null ||
            cell.ChildElements.Any(child => child is not (CellFormula or CellValue)))
            throw Unsupported("array results with unsupported cell metadata");

        // Even when the result range moves intact, the edited axis can change its inputs.
        cell.CellValue = null;
        cell.DataType = null;
    }

    private static string TranslateRelativeFormula(string formula, CellAddress origin, CellAddress destination) =>
        ExcelFormula.TranslateForStructure(formula, origin, destination, Unsupported);
}
