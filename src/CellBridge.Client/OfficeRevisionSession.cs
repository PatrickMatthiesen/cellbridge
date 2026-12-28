namespace CellBridge.Client;

internal sealed class OfficeRevisionSession<T> where T : class
{
    private const int MaxRetainedRevisions = 8;
    private const int MaxCommitAttempts = 4;

    private readonly CellBridgeDocumentSession _document;
    private readonly Func<RawOfficeZip.Snapshot, T> _open;
    private readonly Func<T, long, bool> _tryCache;
    private readonly long _maxSessionBytes;
    private readonly SessionGate _gate = new();
    private readonly LinkedList<OfficePackageRevision> _history = [];
    // Retain parsed content only for the current snapshot. Older revisions keep only their package backing.
    private sealed class View(OfficePackageRevision snapshot, long available)
    {
        internal readonly OfficePackageRevision Snapshot = snapshot;
        internal readonly long Available = available;
        internal T? Model;
    }

    private View _view;
    private OfficePackageRevision Current => _view.Snapshot;
    private long _retainedBytes;
    private Proposal? _pending;

    internal OfficeRevisionSession(CellBridgeDocumentSession documentSession, long maxSessionBytes,
        Func<RawOfficeZip.Snapshot, T> open, Func<T, long, bool> tryCache)
    {
        ArgumentNullException.ThrowIfNull(documentSession);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxSessionBytes);
        _document = documentSession;
        _maxSessionBytes = maxSessionBytes;
        _open = open;
        _tryCache = tryCache;
        var initial = documentSession.BorrowOfficeRevision();
        CheckSize(initial.RetainedBytes);
        _history.AddLast(initial);
        _retainedBytes = initial.RetainedBytes;
        _view = new(initial, _maxSessionBytes - _retainedBytes);
        GetModel(_view); // Validate even when there is no room to retain the parsed model.
    }

    internal string Revision => Volatile.Read(ref _view).Snapshot.Revision;
    internal bool HasPendingCommit => Volatile.Read(ref _pending) is not null;

    internal TResult Read<TResult>(Func<T, TResult> read) => read(GetModel(Volatile.Read(ref _view)));

    private T GetModel(View view)
    {
        if (Volatile.Read(ref view.Model) is { } cached)
            return cached;
        lock (view)
        {
            if (view.Model is { } model)
                return model;
            var parsed = _open(view.Snapshot.Package);
            if (_tryCache(parsed, view.Available))
                Volatile.Write(ref view.Model, parsed);
            return parsed;
        }
    }

    internal TResult Diff<TResult>(string beforeRevision, string afterRevision, int maxChanges,
        Func<T, T, TResult> diff)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(beforeRevision);
        ArgumentException.ThrowIfNullOrWhiteSpace(afterRevision);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxChanges);
        OfficePackageRevision before, after;
        View current;
        lock (_history)
        {
            before = Find(beforeRevision) ?? throw new KeyNotFoundException($"Revision '{beforeRevision}' is not retained.");
            after = Find(afterRevision) ?? throw new KeyNotFoundException($"Revision '{afterRevision}' is not retained.");
            current = _view;
        }
        var previous = before == current.Snapshot ? GetModel(current) : _open(before.Package);
        return diff(previous, before == after ? previous :
            after == current.Snapshot ? GetModel(current) : _open(after.Package));
    }

    internal async Task<string> SyncAsync(CancellationToken cancellationToken)
    {
        await _gate.WaitAsync(cancellationToken).ConfigureAwait(ConfigureAwaitOptions.ForceYielding);
        try
        {
            ThrowIfPending();
            var snapshot = await _document.SyncOfficeAsync(explicitSync: true, cancellationToken).ConfigureAwait(false);
            RememberSyncedSnapshot(snapshot);
            return Current.Revision;
        }
        finally { _gate.Release(); }
    }

    internal async Task<OfficeWriteResult> ApplyAsync(string baseRevision, Func<T, T, MergeResult> merge,
        CancellationToken cancellationToken, bool requireExactRevision = false)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(baseRevision);
        await _gate.WaitAsync(cancellationToken).ConfigureAwait(ConfigureAwaitOptions.ForceYielding);
        try
        {
            ThrowIfPending();
            if (requireExactRevision)
                ThrowIfConditionalReviewUnsupported();
            var original = Find(baseRevision);
            if (original is null)
                return new(OfficeWriteStatus.BaseRevisionUnavailable, Current.Revision, []);
            if (requireExactRevision && Current.Revision != baseRevision)
                return ExactRevisionConflict();

            var originalView = original == Current ? _view : null;
            T? baseline = null;
            await SyncForEditAsync(cancellationToken, requireExactRevision ? null : original).ConfigureAwait(false);
            if (requireExactRevision)
            {
                if (Current.Revision != baseRevision)
                    return ExactRevisionConflict();
                ThrowIfConditionalReviewUnsupported();
            }

            var maxAttempts = requireExactRevision ? 1 : MaxCommitAttempts;
            for (var attempt = 0; attempt < maxAttempts; attempt++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                baseline ??= originalView is null ? _open(original.Package) : GetModel(originalView);
                var result = merge(baseline, original == Current ? baseline : GetModel(_view));
                if (result.Package is not { } package)
                    return new(OfficeWriteStatus.Conflict, Current.Revision, result.Conflicts);

                CheckSize(package.Length + Current.RetainedBytes +
                    (original == Current ? 0 : original.RetainedBytes));
                lock (_history)
                {
                    TrimHistory(package.Length, original);
                    UpdateCacheBudget(package.Length);
                }
                var proposal = new Proposal(Current.Revision, package, result.AddedSlideId, requireExactRevision);
                if (await SendAsync(proposal, cancellationToken).ConfigureAwait(false) is { } outcome)
                    return outcome;

                if (attempt + 1 < maxAttempts)
                {
                    var ceiling = 20 << attempt;
                    await Task.Delay(Random.Shared.Next(ceiling / 2, ceiling + 1), cancellationToken).ConfigureAwait(false);
                }
                await SyncForEditAsync(cancellationToken, requireExactRevision ? null : original).ConfigureAwait(false);
            }

            return requireExactRevision ? ExactRevisionConflict() : new(OfficeWriteStatus.RetryExhausted, Current.Revision, []);
        }
        finally { _gate.Release(); }
    }

    internal async Task<OfficeWriteResult> RetryPendingCommitAsync(CancellationToken cancellationToken)
    {
        await _gate.WaitAsync(cancellationToken).ConfigureAwait(ConfigureAwaitOptions.ForceYielding);
        try
        {
            var pending = _pending ?? throw new InvalidOperationException("There is no unresolved Office proposal.");
            if (pending.RequireExactRevision && !_document.CanRetryConditionalReview)
                return new(OfficeWriteStatus.OutcomeUnknown, Current.Revision, [],
                    Detail: "The original proposal is still pending. The provider no longer advertises conditional writes. " +
                        "Use RetryPendingCommitAsync() when conditional writes are available again. A new edit could duplicate the change.");
            if (await SendAsync(pending, cancellationToken).ConfigureAwait(false) is { } outcome)
                return outcome;

            await SyncForEditAsync(cancellationToken).ConfigureAwait(false);
            if (pending.RequireExactRevision)
                return ExactRevisionConflict();
            return new(OfficeWriteStatus.RetryExhausted, Current.Revision, [],
                Detail: "The recovered proposal had a confirmed revision conflict. Resubmit the edit to rebase.");
        }
        finally { _gate.Release(); }
    }

    private OfficeWriteResult ExactRevisionConflict() =>
        new(OfficeWriteStatus.Conflict, Current.Revision, ["The document revision has changed. List tracked changes again."]);

    private void ThrowIfConditionalReviewUnsupported()
    {
        if (!_document.SupportsConditionalReview)
            throw new NotSupportedException("The Office provider does not support conditional Word review writes.");
    }

    // A null result means the raw session confirmed a coherency conflict.
    private async Task<OfficeWriteResult?> SendAsync(Proposal proposal, CancellationToken cancellationToken)
    {
        CellBridgeCommitResult result;
        OfficePackageRevision? committed;
        try
        {
            (result, committed) = await _document.CommitOfficeUpdateAsync(proposal.Revision, proposal.Package, cancellationToken).ConfigureAwait(false);
        }
        catch (IOException error) when (!cancellationToken.IsCancellationRequested)
        {
            if (!RememberPending(proposal))
                throw;
            return new(OfficeWriteStatus.OutcomeUnknown, Current.Revision, [],
                Detail: $"The original upload may have been applied. {CellBridgeDocumentSession.DescribeSaveFailure(error.InnerException ?? error)} " +
                    "The proposal is still pending. Use RetryPendingCommitAsync() to retry it. A new edit could duplicate the change.");
        }
        catch
        {
            RememberPending(proposal);
            throw;
        }

        Volatile.Write(ref _pending, null);
        if (committed is not null)
        {
            Remember(committed);
            return new(OfficeWriteStatus.Success, result.Revision, [], proposal.AddedSlideId);
        }

        UpdateCacheBudget(0);
        if (result.Status == CellBridgeCommitStatus.Conflict)
            return null;
        var status = result.Status switch
        {
            CellBridgeCommitStatus.OutcomeUnknown => OfficeWriteStatus.OutcomeUnknown,
            CellBridgeCommitStatus.AcknowledgedButUnverified => OfficeWriteStatus.AcknowledgedButUnverified,
            CellBridgeCommitStatus.ContentMismatch => OfficeWriteStatus.ContentMismatch,
            _ => throw new InvalidOperationException("The document session did not return a committed package."),
        };
        return new(status, result.Revision, [], Detail: result.Detail);
    }

    private bool RememberPending(Proposal proposal)
    {
        var pending = _document.HasPendingOfficeUpdate(proposal.Revision, proposal.Package);
        Volatile.Write(ref _pending, pending ? proposal : null);
        if (!pending)
            UpdateCacheBudget(0);
        return pending;
    }

    private async Task SyncForEditAsync(CancellationToken cancellationToken, OfficePackageRevision? keep = null)
    {
        var snapshot = await _document.SyncOfficeAsync(explicitSync: false, cancellationToken).ConfigureAwait(false);
        RememberSyncedSnapshot(snapshot, keep);
    }

    private void RememberSyncedSnapshot(OfficePackageRevision snapshot, OfficePackageRevision? keep = null)
    {
        if (snapshot.Revision == Current.Revision)
            return;
        if (Find(snapshot.Revision) is null)
        {
            T model;
            try
            {
                CheckSize(snapshot.RetainedBytes + (keep?.RetainedBytes ?? 0));
                model = _open(snapshot.Package);
            }
            catch
            {
                snapshot.ClearUnretainedCache();
                throw;
            }
            Remember(snapshot, keep, model);
        }
        else
            Remember(snapshot, keep);
    }

    private OfficePackageRevision? Find(string revision) =>
        _history.FirstOrDefault(snapshot => snapshot.Revision == revision);

    private void Remember(OfficePackageRevision snapshot, OfficePackageRevision? keep = null,
        T? model = null)
    {
        lock (_history)
        {
            var retained = Find(snapshot.Revision);
            if (retained is null)
                _retainedBytes += snapshot.RetainedBytes;
            else
                _history.Remove(retained);
            snapshot = retained ?? snapshot;
            _history.AddLast(snapshot);
            TrimHistory(0, keep);
            var view = new View(snapshot, _maxSessionBytes - _retainedBytes);
            if (model is not null && _tryCache(model, view.Available))
                view.Model = model;
            Volatile.Write(ref _view, view);
        }
    }

    // Give revision evidence and the proposal priority. Publish a fresh view so a concurrent
    // reader finishing an old parse cannot repopulate the cache under the previous limit.
    private void UpdateCacheBudget(long reservedBytes)
    {
        var available = _maxSessionBytes - _retainedBytes - reservedBytes;
        if (_view.Available != available)
            Volatile.Write(ref _view, new(Current, available));
    }

    private void TrimHistory(long reservedBytes, OfficePackageRevision? keep)
    {
        while (_history.Count > MaxRetainedRevisions || _retainedBytes + reservedBytes > _maxSessionBytes)
        {
            var eviction = _history.First!;
            while (eviction == _history.Last || eviction.Value == keep)
                eviction = eviction.Next!;
            _retainedBytes -= eviction.Value.RetainedBytes;
            _history.Remove(eviction);
        }
    }

    private void CheckSize(long bytes)
    {
        if (bytes > _maxSessionBytes)
            throw new InvalidDataException("The document revisions and proposed package exceed the Office session byte limit.");
    }

    private void ThrowIfPending()
    {
        if (_pending is not null)
            throw new InvalidOperationException("Retry the unresolved commit before syncing or editing this document.");
    }

    internal sealed record MergeResult(OfficePackageUpdate? Package, IReadOnlyList<string> Conflicts, uint? AddedSlideId = null);
    private sealed record Proposal(string Revision, OfficePackageUpdate Package, uint? AddedSlideId, bool RequireExactRevision);
}
