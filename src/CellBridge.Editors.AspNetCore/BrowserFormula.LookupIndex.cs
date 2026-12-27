using CellBridge.Client.Excel;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserFormula
{
    internal static readonly AsyncLocal<Action<int>?> LookupCompleted = new();

    internal sealed partial class Calculator
    {
        private const int MinIndexedLookupLength = 32;
        private const int MaxIndexedLookupVectors = 64;
        private const int MaxIndexedLookupKeys = 32_768;
        private readonly Dictionary<(WorkbookRange Range, bool Reverse, int TextLength), LookupIndex> _lookupIndexes = [];
        private int _indexedLookupKeys;

        private int? FindLookupOffset(WorkbookRange keys, CalculationValue key, bool usesPattern, bool reverse, int depth,
            double? approximateMode = null)
        {
            if (_remaining <= 0 || !_budget.HasSteps || depth > MaxEvaluationDepth)
                Step(depth);

            var worksheet = _workbook.GetWorksheet(keys.Sheet);
            var count = VectorLength(keys.Cells);
            // An unmaterialized array or data table cell may have an unavailable value.
            var sparse = key.Type != ExcelCellType.Blank && !worksheet.IntersectsCalculatedRange(keys.Cells) &&
                _workbook.InvalidPreviewFormulas(keys.Sheet) is null;
            var index = sparse && !usesPattern && approximateMode is null ? GetLookupIndex(keys, reverse, count, key) : null;
            var scanned = 0;
            var prefixSteps = 0;
            if (index is { Scanned: > 0 })
            {
                var match = index.Matches.TryGetValue(LookupKey.From(key), out var entry);
                var steps = match ? entry.Steps : index.Steps;
                if (_remaining >= steps && _budget.CanTake(steps))
                {
                    Step(depth, steps);
                    if (match || index.Scanned == count)
                    {
                        return CompleteLookup(keys, count, reverse, match ? entry.Position + 1 : count,
                            match ? LookupOffset(count, reverse, entry.Position) : -1, reads: 0);
                    }
                    scanned = index.Scanned;
                    prefixSteps = steps;
                }
                else
                {
                    // Replay the scan to reach whichever limit is exhausted first.
                    index = null;
                }
            }

            var before = _remaining;
            var reads = 0;
            var bestOffset = -1;
            var bestNumber = 0d;
            foreach (var position in LookupPositions(worksheet, keys.Cells, count, reverse, scanned, sparse))
            {
                ChargeSkippedCells(depth, position - scanned);
                var nonScalarReferences = _nonScalarReferences;
                var offset = LookupOffset(count, reverse, position);
                reads++;
                if (ResolveVectorOffset(keys, offset, depth, trackCell: false) is not { } candidate)
                    return null;

                var matches = IsExactMatch(key, candidate, usesPattern, depth);
                scanned = position + 1;
                // Formula results can depend on the current stack. Index only the scalar prefix before them.
                if (index is not null && (_nonScalarReferences != nonScalarReferences ||
                    !ExtendLookupIndex(index, key, candidate, scanned, prefixSteps + before - _remaining)))
                    index = null;

                if (matches)
                    return CompleteLookup(keys, count, reverse, scanned, offset, reads);
                if (approximateMode is null || candidate.Type != ExcelCellType.Number)
                    continue;

                // Equal candidates keep the first position in search order.
                var closer = approximateMode == -1
                    ? candidate.Number < key.Number && (bestOffset < 0 || candidate.Number > bestNumber)
                    : candidate.Number > key.Number && (bestOffset < 0 || candidate.Number < bestNumber);
                if (closer)
                {
                    bestOffset = offset;
                    bestNumber = candidate.Number;
                }
            }

            ChargeSkippedCells(depth, count - scanned);
            index?.Advance(count, prefixSteps + before - _remaining);
            return CompleteLookup(keys, count, reverse, count, bestOffset, reads);
        }

        private LookupIndex? GetLookupIndex(WorkbookRange keys, bool reverse, int count, CalculationValue key)
        {
            // For a given text length, every exact query charges the same comparison cost per candidate.
            // Number and boolean queries share an index because neither charges for comparisons.
            var textLength = key.Type == ExcelCellType.String ? key.RawValue!.Length : -1;
            if (_checkingCycle || count < MinIndexedLookupLength || textLength > MaxLookupTextLength)
                return null;
            var cacheKey = (keys, reverse, textLength);
            if (_lookupIndexes.TryGetValue(cacheKey, out var index))
                return index;
            if (_lookupIndexes.Count >= MaxIndexedLookupVectors || _indexedLookupKeys >= MaxIndexedLookupKeys)
                return null;
            _lookupIndexes.Add(cacheKey, index = new());
            return index;
        }

        private bool ExtendLookupIndex(LookupIndex index, CalculationValue key, CalculationValue candidate, int scanned, int steps)
        {
            var sameClass = key.Type == ExcelCellType.String
                ? candidate.Type == ExcelCellType.String && candidate.RawValue!.Length == key.RawValue!.Length
                : candidate.Type is ExcelCellType.Number or ExcelCellType.Boolean;
            if (sameClass)
            {
                if (_indexedLookupKeys >= MaxIndexedLookupKeys)
                    return false;
                // Keep the first offset and its cumulative cost in this search direction.
                if (index.Matches.TryAdd(LookupKey.From(candidate), (scanned - 1, steps)))
                    _indexedLookupKeys++;
            }
            index.Advance(scanned, steps);
            return true;
        }

        private sealed class LookupIndex
        {
            internal readonly Dictionary<LookupKey, (int Position, int Steps)> Matches = new(
                EqualityComparer<LookupKey>.Create(
                    (first, second) => first.Type == second.Type && first.Number == second.Number &&
                        StringComparer.OrdinalIgnoreCase.Equals(first.Text, second.Text),
                    key => HashCode.Combine(key.Type, key.Number,
                        key.Text is null ? 0 : StringComparer.OrdinalIgnoreCase.GetHashCode(key.Text))));
            internal int Scanned { get; private set; }
            internal int Steps { get; private set; }

            internal void Advance(int scanned, int steps)
            {
                Scanned = scanned;
                Steps = steps;
            }
        }

        private readonly record struct LookupKey(ExcelCellType Type, double Number, string? Text)
        {
            internal static LookupKey From(CalculationValue value) => new(value.Type,
                value.Type == ExcelCellType.Boolean ? (IsTrue(value.RawValue) ? 1 : 0) : value.Number,
                value.Type == ExcelCellType.String ? value.RawValue : null);
        }

        private static IEnumerable<int> LookupPositions(ExcelWorksheet worksheet, CellRange cells, int count, bool reverse,
            int scanned, bool sparse)
        {
            if (!sparse)
            {
                for (var position = scanned; position < count; position++)
                    yield return position;
                yield break;
            }
            if (!reverse)
            {
                foreach (var address in worksheet.Addresses(VectorSlice(cells, scanned, count - 1)))
                    yield return VectorOffset(cells, address);
                yield break;
            }

            foreach (var address in worksheet.AddressesInReverse(VectorSlice(cells, 0, count - scanned - 1)))
                yield return count - 1 - VectorOffset(cells, address);
        }

        private int CompleteLookup(WorkbookRange keys, int count, bool reverse, int scanned, int offset, int reads)
        {
            _trace?.AddRange(new WorkbookRange(keys.Sheet,
                reverse ? VectorSlice(keys.Cells, count - scanned, count - 1) : VectorSlice(keys.Cells, 0, scanned - 1)));
            LookupCompleted.Value?.Invoke(reads);
            return offset;
        }

        private static int LookupOffset(int count, bool reverse, int position) => reverse ? count - 1 - position : position;

        private static int VectorOffset(CellRange cells, CellAddress address) =>
            RowCount(cells) == 1 ? address.Column - cells.Start.Column : address.Row - cells.Start.Row;

        private static CellAddress VectorAddress(CellRange cells, int offset) => RowCount(cells) == 1
            ? new CellAddress(cells.Start.Row, cells.Start.Column + offset)
            : new CellAddress(cells.Start.Row + offset, cells.Start.Column);

        private static CellRange VectorSlice(CellRange cells, int start, int end) =>
            new(VectorAddress(cells, start), VectorAddress(cells, end));
    }
}
