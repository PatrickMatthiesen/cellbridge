using System.Collections.Frozen;
using System.Collections.Immutable;
using CellBridge.Client.Excel;
using Microsoft.Extensions.Caching.Memory;
using Microsoft.Extensions.Primitives;

namespace CellBridge.Editors.AspNetCore;

internal static partial class BrowserFormula
{
    internal readonly record struct FormulaCell(uint Sheet, CellAddress Address);

    internal static readonly AsyncLocal<Action<uint, string>?> FormulaEvaluated = new();

    internal sealed class RetryColdCalculation : Exception;

    internal static class CalculationCache
    {
        private static readonly MemoryCache Cache = new(new MemoryCacheOptions { SizeLimit = 24 * 1024 * 1024 });
        private static readonly object WriteLock = new();

        internal static CalculationSnapshot? Find(string key) =>
            Cache.TryGetValue(key, out CalculationSnapshot? snapshot) ? snapshot : null;

        internal static void Store(string? key, CalculationSnapshot? snapshot)
        {
            if (key is null || snapshot is not { Entries.Count: > 0 })
                return;

            lock (WriteLock)
            {
                if (Find(key) is { } existing && existing.Entries.Count >= snapshot.Entries.Count)
                    return;
                var lifetime = TimeSpan.FromMinutes(2);
                var expiration = new CancellationTokenSource(lifetime);
                var options = new MemoryCacheEntryOptions
                {
                    AbsoluteExpirationRelativeToNow = lifetime,
                    Size = snapshot.Size
                };
                options.AddExpirationToken(new CancellationChangeToken(expiration.Token));
                options.RegisterPostEvictionCallback(static (_, _, _, state) => ((CancellationTokenSource)state!).Dispose(),
                    expiration);
                Cache.Set(key, snapshot, options);
            }
        }
    }

    internal sealed class CalculationSnapshot
    {
        private readonly Lazy<DependencyIndex> _dependents;
        internal ImmutableDictionary<FormulaCell, CachedFormula> Entries { get; }
        internal long Size { get; }
        internal int Work { get; }

        private CalculationSnapshot(ImmutableDictionary<FormulaCell, CachedFormula> entries, long size, int work)
        {
            Entries = entries;
            Size = size;
            Work = work;
            _dependents = new(() => DependencyIndex.Create(entries));
        }

        internal CalculationSnapshot? Invalidate(IEnumerable<FormulaCell> changes)
        {
            var (cells, ranges) = _dependents.Value;
            var dirty = changes.ToHashSet();
            var pending = new Queue<FormulaCell>(dirty);
            var remainingChecks = 1_000_000;
            var size = Size;
            var work = Work;
            while (pending.TryDequeue(out var cell))
            {
                if (Entries.TryGetValue(cell, out var entry))
                {
                    size -= entry.Size;
                    work -= entry.Cost.OwnSteps;
                }
                if (cells.TryGetValue(cell, out var dependents))
                    foreach (var dependent in dependents)
                        Enqueue(dependent);
                if (!ranges.TryGetValue(cell.Sheet, out var sheetRanges))
                    continue;
                if ((remainingChecks -= sheetRanges.Length) < 0)
                    return null;
                foreach (var (range, dependent) in sheetRanges)
                    if (range.Contains(cell.Address))
                        Enqueue(dependent);
            }
            return size == Size ? this : Create(Entries.RemoveRange(dirty), size, work);

            void Enqueue(FormulaCell cell)
            {
                if (dirty.Add(cell))
                    pending.Enqueue(cell);
            }
        }

        internal static CalculationSnapshot? Create(ImmutableDictionary<FormulaCell, CachedFormula> entries, long size, int work)
        {
            return entries.Count > 0 && size <= MaxSnapshotBytes ? new(entries, size, work) : null;
        }

        private sealed record DependencyIndex(FrozenDictionary<FormulaCell, ImmutableArray<FormulaCell>> Cells,
            FrozenDictionary<uint, ImmutableArray<(CellRange Range, FormulaCell Dependent)>> Ranges)
        {
            internal static DependencyIndex Create(ImmutableDictionary<FormulaCell, CachedFormula> entries)
            {
                var cells = new Dictionary<FormulaCell, List<FormulaCell>>();
                var ranges = new Dictionary<uint, List<(CellRange Range, FormulaCell Dependent)>>();
                foreach (var (formula, entry) in entries)
                {
                    foreach (var cell in entry.Cells)
                    {
                        if (!cells.TryGetValue(cell, out var dependents))
                            cells.Add(cell, dependents = []);
                        dependents.Add(formula);
                    }
                    foreach (var range in entry.Ranges)
                    {
                        if (!ranges.TryGetValue(range.Sheet, out var dependents))
                            ranges.Add(range.Sheet, dependents = []);
                        dependents.Add((range.Cells, formula));
                    }
                }
                return new(cells.ToFrozenDictionary(pair => pair.Key, pair => pair.Value.ToImmutableArray()),
                    ranges.ToFrozenDictionary(pair => pair.Key, pair => pair.Value.ToImmutableArray()));
            }
        }
    }

    private const int MaxSnapshotBytes = 4 * 1024 * 1024;

    internal readonly record struct FormulaCost(int OwnSteps, int ExpandedSteps, int Depth, bool Reusable);

    internal sealed record CachedFormula(CalculationValue Result, bool CanAuthor, FormulaCost Cost,
        ImmutableArray<FormulaCell> Cells, ImmutableArray<WorkbookRange> Ranges)
    {
        // Include both the formula entry and its share of the reverse dependency index.
        internal long Size => 256L + 128L * Cells.Length + 64L * Ranges.Length + 2L * (Result.RawValue?.Length ?? 0);
    }

    internal sealed partial class Calculator
    {
        private CalculationSnapshot? _seed;
        private ImmutableDictionary<FormulaCell, CachedFormula>.Builder? _completed;
        private readonly Dictionary<FormulaCell, FormulaCost> _costs = [];
        private FormulaTrace? _trace;
        private bool _canTrack;
        private long _trackedBytes;
        private int _trackedWork;
        private int _trackedDependencies;

        internal void TrackCalculations(CalculationSnapshot? seed)
        {
            if (_iterationLimit > 0)
                return;

            // Reserve the work these formulas would have used in a cold calculation.
            if (seed is not null && _budget.CanTake(seed.Work))
            {
                _seed = seed;
                _budget.Take(seed.Work);
            }
            _canTrack = true;
        }

        internal CalculationSnapshot? Snapshot() => !_canTrack ? null : _completed is { } completed
            ? CalculationSnapshot.Create(completed.ToImmutable(),
                (_seed?.Size ?? 0) + _trackedBytes, (_seed?.Work ?? 0) + _trackedWork) : _seed;

        private CachedFormula? FindPrevious(FormulaCell cell) => _seed?.Entries.GetValueOrDefault(cell);

        private void CalculationExceededLimit()
        {
            if (_seed is not null)
                throw new RetryColdCalculation();
            _canTrack = false;
        }

        private sealed class FormulaTrace(Calculator owner, int depth, int textLength)
        {
            internal HashSet<FormulaCell>? Cells { get; private set; }
            internal HashSet<WorkbookRange>? Ranges { get; private set; }
            private int _ownSteps = textLength;
            private int _expandedSteps = textLength;
            private int _depth;
            internal bool Reusable { get; set; } = true;

            internal void AddCell(FormulaCell cell)
            {
                if (owner._canTrack && (Cells ??= []).Add(cell))
                    owner.TrackDependency();
            }

            internal void AddRange(WorkbookRange range)
            {
                if (range.Cells.Start == range.Cells.End)
                    AddCell(new FormulaCell(range.Sheet, range.Cells.Start));
                else if (owner._canTrack && (Ranges ??= []).Add(range))
                    owner.TrackDependency();
            }

            internal void Step(int at, int units)
            {
                _ownSteps += units;
                _expandedSteps += units;
                _depth = Math.Max(_depth, at - depth);
            }

            internal void Reference(int at, FormulaCost cost)
            {
                _expandedSteps = Math.Min(MaxStepsPerCell + 1, _expandedSteps + cost.ExpandedSteps);
                _depth = Math.Max(_depth, at - depth + cost.Depth);
                Reusable &= cost.Reusable;
            }

            internal FormulaCost Cost() => new(_ownSteps, _expandedSteps, _depth, Reusable);
        }

        private void TrackDependency()
        {
            if (++_trackedDependencies > 100_000)
                StopRecording();
        }

        private void CompleteTrace(FormulaCell cell, FormulaTrace trace, CalculationValue? result, bool canAuthor)
        {
            if (!_canTrack)
                return;
            var cost = trace.Cost() with { Reusable = trace.Reusable && result is not null };
            // A warm hit can hide the cost and depth of a newly expanded dependency.
            // These bounds include every referenced formula even if cold calculation would memoize one.
            if (cost.ExpandedSteps > MaxStepsPerCell || cost.Depth > MaxEvaluationDepth)
            {
                CalculationExceededLimit();
                return;
            }
            if (_costs.Count >= 20_000)
            {
                StopRecording();
                return;
            }
            _costs[cell] = cost;
            if (!cost.Reusable)
                return;

            var entry = new CachedFormula(result!.Value, canAuthor, cost,
                trace.Cells?.ToImmutableArray() ?? [], trace.Ranges?.ToImmutableArray() ?? []);
            _trackedBytes += entry.Size;
            _trackedWork += cost.OwnSteps;
            if (_trackedBytes > MaxSnapshotBytes)
            {
                StopRecording();
                return;
            }
            (_completed ??= (_seed?.Entries ?? ImmutableDictionary<FormulaCell, CachedFormula>.Empty).ToBuilder())[cell] = entry;
        }

        private void StopRecording()
        {
            // Restart with no cross-request state whenever the trace could no longer account for warm hits.
            if (_seed is not null)
                throw new RetryColdCalculation();
            _canTrack = false;
        }

        private void ObserveReference(FormulaCell cell, int depth)
        {
            if (_trace is not { } trace)
                return;
            if (_costs.TryGetValue(cell, out var cost))
                trace.Reference(depth, cost);
            else
                trace.Reusable = false;
        }
    }
}
