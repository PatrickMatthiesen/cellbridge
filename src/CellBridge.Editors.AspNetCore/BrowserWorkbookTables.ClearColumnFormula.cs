using CellBridge.Client.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserWorkbookTables
{
    private static void ClearColumnFormula(ExcelPackage package, uint sheetId, Workbook workbook, WorksheetPart sheet,
        TableEntry target, SheetCells cells, TableColumn[] columns, int index, int lastDataRow)
    {
        var column = columns[index];
        if (column.CalculatedColumnFormula?.Text is not { } formula)
            throw BrowserWorkbook.InputError("Choose a column with a calculated formula.");
        if (BrowserFormula.ReadCalculatedColumn(formula, Definition(target.Part).DisplayName!.Value!) is not { } parsed ||
            workbook.CalculationProperties?.FullPrecision?.Value == false ||
            !target.Part.GetParentParts().Take(2).SequenceEqual([sheet]) ||
            target.Part.HyperlinkRelationships.Any() || target.Part.DataPartReferenceRelationships.Any() ||
            WorksheetRoot(sheet).ChildElements.Any(child => child is ProtectedRanges or CustomSheetViews))
            throw BrowserWorkbook.InputError("Open this workbook in Excel to convert this calculated column to values.");

        var data = TableColumnDataRange(target, index, lastDataRow);
        RejectColumnCellConflicts(sheet, cells, data);
        RequirePlainColumnInputs(target, cells, columns, index, lastDataRow, parsed.Headers, checkMetadata: true);

        var calculator = new BrowserFormula.WorkbookCalculator(package, new());
        var values = new List<(Cell Cell, string Text)>();
        foreach (var address in data.Enumerate(BrowserWorkbook.Grid.End.Row))
        {
            if (cells.Find(address) is not { } cell || HasCellMetadata(cell) || cell.InlineString is not null ||
                cell.DataType?.Value is { } type && type != CellValues.Number ||
                cell.GetAttributes().Any(attribute => attribute.NamespaceUri.Length != 0 ||
                    attribute.LocalName is not ("r" or "s" or "t")) ||
                cell.Elements<CellFormula>().Skip(1).Any() || cell.Elements<CellValue>().Skip(1).Any() ||
                cell.CellFormula is not { } entry || !IsNormalTableFormula(entry) ||
                entry.GetAttributes().Any(attribute => attribute.NamespaceUri.Length != 0 || attribute.LocalName != "t") ||
                entry.Text != formula)
                throw BrowserWorkbook.InputError($"Cell {address} must match the calculated column formula to convert it to a value.");

            var (supported, result) = calculator.Calculate(sheetId, address, formula);
            if (!supported || result is not { Type: ExcelCellType.Number, RawValue: { } value } ||
                !ExcelPlainValidation.TryExcelNumber(value, out var current, stored: true))
                throw BrowserWorkbook.InputError($"Cell {address} must have a verifiable numeric result to convert it to a value.");

            // Browser-created formulas can lack a stored value. If Excel supplied one, verify it before keeping it.
            if (cell.CellValue?.Text is { Length: > 0 } cached)
            {
                if (!ExcelPlainValidation.TryExcelNumber(cached, out var number, stored: true) || number != current)
                    throw BrowserWorkbook.InputError($"Recalculate this workbook in Excel before converting cell {address} to a value.");
                value = cached;
            }
            values.Add((cell, value));
        }

        foreach (var (cell, text) in values)
        {
            cell.CellFormula = null;
            if (cell.CellValue?.Text != text)
                cell.CellValue = new CellValue(text);
        }
        column.CalculatedColumnFormula = null;
    }
}
