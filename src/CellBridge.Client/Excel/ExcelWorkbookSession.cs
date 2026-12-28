namespace CellBridge.Client.Excel;

public sealed record ExcelWorkbookSummary(string Revision, IReadOnlyList<ExcelSheet> Sheets, bool Date1904);

public sealed record ExcelRangeSnapshot(string Revision, IReadOnlyList<ExcelCell> Cells);

public sealed record ExcelWorkbookCellChange(uint SheetId, string Address, ExcelCellValue Before, ExcelCellValue After);

public sealed record ExcelWorkbookSyncResult(string Revision, IReadOnlyList<ExcelWorkbookCellChange> Changes, bool Truncated);

/// <summary>Applies revision-based Excel edits through a caller-owned document session.</summary>
public sealed partial class ExcelWorkbookSession : IExcelDocumentSession
{
    private sealed record Proposal(string Revision, OfficePackageUpdate Package, uint? AddedSheetId, bool IsTyped = false);
    private readonly CellBridgeDocumentSession _document;
    private readonly ExcelWorkbookLimits _limits;
    private readonly SessionGate _gate = new();
    private readonly LinkedList<OfficePackageRevision> _history = [];
    private long _retainedBytes;
    private Proposal? _unresolved;
    private CellBridgeCommitResult? _commitRequiringSync;
    private OfficePackageRevision? _syncBaseline;

    public ExcelWorkbookSession(CellBridgeDocumentSession documentSession, ExcelWorkbookLimits? limits = null)
    {
        ArgumentNullException.ThrowIfNull(documentSession);
        _document = documentSession;
        _limits = limits ?? new ExcelWorkbookLimits();
        _limits.Validate();
        var initial = Remember(_document.BorrowOfficeRevision());
        if (_limits.TrackSyncChanges) _syncBaseline = initial;
    }

    public bool HasPendingCommit => Volatile.Read(ref _unresolved) is not null;

    /// <summary>Returns the revision of the current workbook snapshot.</summary>
    public string Revision => Capture().Revision;

    /// <summary>Validates the current snapshot as a standard .xlsx package and returns its revision.</summary>
    public string GetValidatedRevision() => Capture().Validate();

    public ExcelWorkbookSummary GetWorkbookSummary() => Capture().Summary();

    public IReadOnlyList<ExcelSheet> ListSheets() => GetWorkbookSummary().Sheets;

    public IReadOnlyList<ExcelCell> ReadRange(uint sheetId, string a1Range, int maxCells = 10_000) =>
        ReadRangeAtRevision(sheetId, a1Range, maxCells).Cells;

    /// <summary>Returns cells and the revision to supply when applying edits based on them.</summary>
    public ExcelRangeSnapshot ReadRangeAtRevision(uint sheetId, string a1Range, int maxCells = 10_000) =>
        Capture().Range(sheetId, a1Range, maxCells);

    public async Task<string> SyncAsync(CancellationToken cancellationToken = default)
    {
        await _gate.WaitAsync(cancellationToken).ConfigureAwait(ConfigureAwaitOptions.ForceYielding);
        try
        {
            ThrowIfUnresolved();
            var latest = Remember(await _document.SyncOfficeAsync(explicitSync: true, cancellationToken));
            _commitRequiringSync = null;
            if (_syncBaseline is not null) _syncBaseline = latest;
            TrimHistory();
            return latest.Revision;
        }
        finally { Release(); }
    }

    /// <summary>Reports changes in cell values since opening or the last explicit sync.</summary>
    /// <remarks>Enable <see cref="ExcelWorkbookLimits.TrackSyncChanges"/> to retain the comparison revision.</remarks>
    public async Task<ExcelWorkbookSyncResult> SyncWithChangesAsync(int maxChanges,
        CancellationToken cancellationToken = default)
    {
        if (maxChanges < 1 || maxChanges > _limits.MaxCellsPerOperation)
            throw new ArgumentOutOfRangeException(nameof(maxChanges));
        await _gate.WaitAsync(cancellationToken).ConfigureAwait(ConfigureAwaitOptions.ForceYielding);
        try
        {
            ThrowIfUnresolved();
            var before = _syncBaseline ?? throw new InvalidOperationException("Enable workbook sync change tracking first.");
            var latest = Remember(await _document.SyncOfficeAsync(explicitSync: true, cancellationToken));
            var (changes, truncated) = before.Revision == latest.Revision
                ? (Array.Empty<ExcelWorkbookCellChange>(), false)
                : ExcelWorkbook.DiffValues(before.Package, latest.Package, maxChanges, _limits, Budget(), cancellationToken);
            _commitRequiringSync = null;
            _syncBaseline = latest;
            TrimHistory();
            return new(latest.Revision, changes, truncated);
        }
        finally { Release(); }
    }

    public Task<ExcelWriteResult> SetCellsAsync(uint sheetId, IEnumerable<ExcelCellEdit> edits, string baseRevision,
        IReadOnlyDictionary<string, ExcelCellValue>? expectedValues = null,
        ExcelConflictPolicy policy = ExcelConflictPolicy.FailWithConflict, CancellationToken cancellationToken = default) =>
        WriteAsync(baseRevision, (original, budget) =>
        {
            var changes = ExcelWorkbook.ParseEdits(edits, _limits.MaxCellsPerOperation, budget);
            var expected = expectedValues is null ? null : ExcelWorkbook.ParseEdits(
                expectedValues.Select(pair => new ExcelCellEdit(pair.Key, pair.Value)), _limits.MaxCellsPerOperation,
                budget, validateValues: false);
            return latest =>
            {
                var attemptBudget = Budget();
                attemptBudget.Charge(IntentBytes(changes, expected));
                return ExcelWorkbook.MergeCells(original.Package, latest.Package, original.Revision == latest.Revision,
                    sheetId, changes, expected, policy, _limits, attemptBudget);
            };
        }, cancellationToken);

    public Task<ExcelWriteResult> ClearRangeAsync(uint sheetId, string a1Range, string baseRevision,
        CancellationToken cancellationToken = default) =>
        SetCellsAsync(sheetId, CellRange.Parse(a1Range).Enumerate(_limits.MaxCellsPerOperation)
            .Select(address => new ExcelCellEdit(address.ToString(), ExcelCellValue.Blank)), baseRevision,
            cancellationToken: cancellationToken);

    public Task<ExcelWriteResult> AddSheetAsync(string sheetName, CancellationToken cancellationToken = default) =>
        WriteAsync(null, (original, _) => latest =>
        {
            using var workbook = new ExcelPackage(latest.Package, _limits, Budget());
            if (latest.Revision != original.Revision && workbook.ListSheets().Any(sheet =>
                    string.Equals(sheet.Name, sheetName, StringComparison.OrdinalIgnoreCase)))
                return new ExcelSessionMergeResult(ExcelWriteStatus.StructuralConflict, null, [], "A sheet with that name was added.");
            var sheetId = workbook.AddSheet(sheetName);
            return new ExcelSessionMergeResult(ExcelWriteStatus.Success, workbook.SaveForSession(), []) { AddedSheetId = sheetId };
        }, cancellationToken);

    /// <summary>Resends an unresolved proposal with its original revision and package.</summary>
    public async Task<ExcelWriteResult> RetryPendingCommitAsync(CancellationToken cancellationToken = default)
    {
        await _gate.WaitAsync(cancellationToken).ConfigureAwait(ConfigureAwaitOptions.ForceYielding);
        try
        {
            var pending = _unresolved is { IsTyped: false } legacy ? legacy :
                throw new InvalidOperationException("There is no unresolved proposal from the revision-based Excel methods.");
            var result = await SendProposalAsync(pending, cancellationToken);
            if (result.Status != CellBridgeCommitStatus.Conflict)
                return WriteResult(result, pending.AddedSheetId);
            var latest = Remember(await _document.SyncOfficeAsync(explicitSync: false, cancellationToken));
            return new ExcelWriteResult(ExcelWriteStatus.RetryExhausted, latest.Revision, [],
                "The recovered proposal had a confirmed revision conflict. Resubmit the original edits to rebase.");
        }
        finally { Release(); }
    }

    private async Task<ExcelWriteResult> WriteAsync(string? baseRevision,
        Func<OfficePackageRevision, PackageMemoryBudget, Func<OfficePackageRevision, ExcelSessionMergeResult>> createEdit,
        CancellationToken cancellationToken)
    {
        await _gate.WaitAsync(cancellationToken).ConfigureAwait(ConfigureAwaitOptions.ForceYielding);
        try
        {
            ThrowIfUnresolved();
            var current = Remember(_document.BorrowOfficeRevision(), baseRevision);
            var original = baseRevision is null ? current : _history.FirstOrDefault(snapshot => snapshot.Revision == baseRevision);
            if (original is null)
                return new ExcelWriteResult(ExcelWriteStatus.BaseRevisionUnavailable, current.Revision, []);

            var apply = createEdit(original, Budget());
            current = Remember(await _document.SyncOfficeAsync(explicitSync: false, cancellationToken), original.Revision);
            for (var attempt = 0; attempt < _limits.MaxCommitAttempts; attempt++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var edit = apply(current);
                if (edit.Status != ExcelWriteStatus.Success || edit.Package is null)
                    return new ExcelWriteResult(edit.Status, current.Revision, edit.Conflicts, edit.Detail);

                var proposal = new Proposal(current.Revision, edit.Package, edit.AddedSheetId);
                var result = await SendProposalAsync(proposal, cancellationToken);
                if (result.Status != CellBridgeCommitStatus.Conflict)
                    return WriteResult(result, proposal.AddedSheetId);
                if (attempt + 1 < _limits.MaxCommitAttempts)
                {
                    var ceiling = 20 * (1 << Math.Min(attempt, 5));
                    await Task.Delay(Random.Shared.Next(ceiling / 2, ceiling + 1), cancellationToken);
                }
                current = Remember(await _document.SyncOfficeAsync(explicitSync: false, cancellationToken), original.Revision);
            }

            return new ExcelWriteResult(ExcelWriteStatus.RetryExhausted, current.Revision, []);
        }
        finally
        {
            TrimHistory();
            Release();
        }
    }

    private async Task<CellBridgeCommitResult> SendProposalAsync(Proposal proposal, CancellationToken cancellationToken)
    {
        if (_unresolved is null)
            Budget().Charge(proposal.Package.Length);

        CellBridgeCommitResult result;
        OfficePackageRevision? committed;
        try
        {
            (result, committed) = await _document.CommitOfficeUpdateAsync(proposal.Revision, proposal.Package, cancellationToken);
        }
        catch (Exception error)
        {
            _unresolved = _document.HasPendingOfficeUpdate(proposal.Revision, proposal.Package) ? proposal : null;
            if (_unresolved is { IsTyped: false } && error is IOException lost && !cancellationToken.IsCancellationRequested)
                return new(CellBridgeCommitStatus.OutcomeUnknown, proposal.Revision)
                {
                    Detail = CellBridgeDocumentSession.DescribePendingOfficeSave(lost),
                };
            throw;
        }

        _unresolved = null;
        _commitRequiringSync = result.Status is CellBridgeCommitStatus.Committed or CellBridgeCommitStatus.Conflict
            ? null : result;
        if (committed is not null)
            Remember(committed);
        return result;
    }

    private OfficePackageRevision Remember(OfficePackageRevision snapshot, string? keep = null)
    {
        var old = _history.FirstOrDefault(entry => entry.Revision == snapshot.Revision);
        if (old is not null)
        {
            Publish(old);
            return old;
        }
        if (snapshot.Package.Length > _limits.MaxPackageBytes || snapshot.RetainedBytes > _limits.MaxSessionBytes)
        {
            snapshot.ClearUnretainedCache();
            throw new InvalidDataException("The workbook exceeds the Excel session package limit.");
        }
        var protectedBytes = _history.Where(entry => entry.Revision == keep || entry == _syncBaseline)
            .Sum(entry => entry.RetainedBytes);
        if (snapshot.RetainedBytes + protectedBytes + (_unresolved?.Package.Length ?? 0) > _limits.MaxSessionBytes)
        {
            snapshot.ClearUnretainedCache();
            throw new InvalidDataException("The workbook exceeds the Excel session memory budget.");
        }
        _history.AddLast(snapshot);
        _retainedBytes += snapshot.RetainedBytes;
        TrimHistory(keep);
        Publish(snapshot);
        return snapshot;
    }

    private void TrimHistory(string? keep = null)
    {
        var latest = _history.Last?.Value;
        var retainedCount = _history.Count(entry => entry == latest || entry == _syncBaseline || entry.Revision == keep);
        while (_retainedBytes + (_unresolved?.Package.Length ?? 0) > _limits.MaxSessionBytes ||
               _history.Count > Math.Max(_limits.MaxRetainedRevisions, retainedCount))
        {
            var eviction = _history.First!;
            while (eviction.Value.Revision == keep || eviction.Value == _syncBaseline || eviction.Value == latest)
                eviction = eviction.Next!;
            _retainedBytes -= eviction.Value.RetainedBytes;
            _history.Remove(eviction);
        }
    }

    private PackageMemoryBudget Budget() => new(_limits.MaxSessionBytes - _retainedBytes - (_unresolved?.Package.Length ?? 0));

    private static long IntentBytes(Dictionary<CellAddress, ExcelCellValue> edits,
        Dictionary<CellAddress, ExcelCellValue>? expected) =>
        edits.Values.Sum(value => 200L + (value.RawValue?.Length ?? 0) * 8L) +
        (expected?.Values.Sum(value => 200L + (value.RawValue?.Length ?? 0) * 8L) ?? 0L);

    private static ExcelWriteResult WriteResult(CellBridgeCommitResult result, uint? addedSheetId = null) => result.Status switch
    {
        CellBridgeCommitStatus.Committed => new(ExcelWriteStatus.Success, result.Revision, []) { AddedSheetId = addedSheetId },
        CellBridgeCommitStatus.AcknowledgedButUnverified => new(ExcelWriteStatus.AcknowledgedButUnverified,
            result.Revision, [], result.Detail),
        CellBridgeCommitStatus.ContentMismatch => new(ExcelWriteStatus.ContentMismatch, result.Revision, [], result.Detail),
        CellBridgeCommitStatus.OutcomeUnknown => new(ExcelWriteStatus.OutcomeUnknown, result.Revision, [], result.Detail),
        _ => throw new InvalidOperationException("The Office provider returned an unexpected commit status."),
    };

    private void ThrowIfUnresolved()
    {
        if (_unresolved is not null)
            throw new InvalidOperationException("Retry the unresolved commit before syncing or editing this workbook.");
    }
}
