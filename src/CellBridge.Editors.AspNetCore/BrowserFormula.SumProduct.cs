using CellBridge.Client.Excel;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserFormula
{
    internal sealed partial class Calculator
    {
        private CalculationValue? EvaluateSumProduct(Expression[] arguments, int depth)
        {
            var ranges = new WorkbookRange[arguments.Length];
            for (var index = 0; index < arguments.Length; index++)
            {
                if (FindRange(_sheet, arguments[index]) is not { } range)
                    return null;
                ranges[index] = range;
            }

            var rows = RowCount(ranges[0].Cells);
            var columns = ColumnCount(ranges[0].Cells);
            if (ranges.Any(range => RowCount(range.Cells) != rows || ColumnCount(range.Cells) != columns))
                return ValueError;

            var offsets = AggregateOffsets(ranges, rows, columns, ranges.Length, depth, out var trackCell);
            var total = 0d;
            foreach (var (row, column) in offsets)
            {
                var product = 1d;
                foreach (var range in ranges)
                {
                    var result = ResolveAggregateOffset(range, row, column, depth, trackCell);
                    if (result is not { } value || value.Type == ExcelCellType.Error)
                        return result;
                    product *= value.Type == ExcelCellType.Number ? value.Number : 0;
                }
                total += product;
            }
            return Number(total);
        }
    }
}
