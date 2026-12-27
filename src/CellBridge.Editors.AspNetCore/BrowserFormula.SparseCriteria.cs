using CellBridge.Client.Excel;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserFormula
{
    internal sealed partial class Calculator
    {
        private const int MinSparseAggregateCells = 32;

        private IEnumerable<(int Row, int Column)> AggregateOffsets(WorkbookRange[] ranges, int rows, int columns,
            int blankSteps, int depth, out bool trackCell)
        {
            trackCell = true;
            var length = (long)rows * columns;
            if (blankSteps == 0 || length < MinSparseAggregateCells)
                return DenseAggregateOffsets(rows, columns);

            if (ranges.Distinct().Any(range => _workbook.GetWorksheet(range.Sheet).IntersectsCalculatedRange(range.Cells) ||
                _workbook.InvalidPreviewFormulas(range.Sheet) is { Count: > 0 }))
                return DenseAggregateOffsets(rows, columns);

            // Only ranges reached by an all-missing offset can turn a skipped offset into a match or error.
            var sources = ranges.Take(blankSteps).Distinct().ToArray();
            foreach (var range in sources)
                _trace?.AddRange(range);
            trackCell = false;
            return SparseAggregateOffsets(sources, rows, columns, blankSteps, depth);
        }

        private static IEnumerable<(int Row, int Column)> DenseAggregateOffsets(int rows, int columns)
        {
            for (var row = 0; row < rows; row++)
                for (var column = 0; column < columns; column++)
                    yield return (row, column);
        }

        private IEnumerable<(int Row, int Column)> SparseAggregateOffsets(
            WorkbookRange[] sources, int rows, int columns, int blankSteps, int depth)
        {
            // Merge stored positions in offset order so the caller sees the usual evaluation order.
            var pending = new PriorityQueue<int, long>(sources.Length);
            var addresses = new IEnumerator<CellAddress>[sources.Length];
            // A search for an empty column visits every stored row. Bound lookahead in each
            // source until the caller has evaluated and paid for the preceding rows.
            for (var startRow = 0; startRow < rows;)
            {
                var endRow = Math.Min(rows, Math.Max(1, startRow * 4));
                try
                {
                    for (var index = 0; index < sources.Length; index++)
                    {
                        var range = sources[index];
                        var worksheet = _workbook.GetWorksheet(range.Sheet);
                        var cells = range.Cells;
                        var window = new CellRange(
                            new CellAddress(cells.Start.Row + startRow, cells.Start.Column),
                            new CellAddress(cells.Start.Row + endRow - 1, cells.End.Column));
                        addresses[index] = worksheet.Addresses(window).GetEnumerator();
                        if (addresses[index].MoveNext())
                            pending.Enqueue(index, Offset(index));
                    }

                    var next = (long)startRow * columns;
                    while (pending.TryPeek(out _, out var offset))
                    {
                        ChargeSkippedCells(depth, (offset - next) * blankSteps);
                        yield return ((int)(offset / columns), (int)(offset % columns));
                        next = offset + 1;
                        do
                        {
                            var index = pending.Dequeue();
                            if (addresses[index].MoveNext())
                                pending.Enqueue(index, Offset(index));
                        }
                        while (pending.TryPeek(out _, out var following) && following == offset);
                    }
                    ChargeSkippedCells(depth, ((long)endRow * columns - next) * blankSteps);
                }
                finally
                {
                    foreach (var enumerator in addresses)
                        enumerator?.Dispose();
                }
                startRow = endRow;
            }

            long Offset(int index)
            {
                var address = addresses[index].Current;
                var start = sources[index].Cells.Start;
                return (long)(address.Row - start.Row) * columns + address.Column - start.Column;
            }
        }

        private CalculationValue? ResolveAggregateOffset(WorkbookRange range, int row, int column, int depth, bool trackCell) =>
            Resolve(new FormulaCell(range.Sheet, new CellAddress(
                range.Cells.Start.Row + row, range.Cells.Start.Column + column)), depth, trackCell);
    }
}
