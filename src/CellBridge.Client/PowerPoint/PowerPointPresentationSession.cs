namespace CellBridge.Client.PowerPoint;

/// <summary>Reads PowerPoint revisions and applies edits through a caller-owned document session.</summary>
public sealed partial class PowerPointPresentationSession : IPowerPointDocumentSession
{
    private readonly OfficeRevisionSession<PowerPointPresentation> _session;

    /// <summary>Opens the current PowerPoint package and limits retained revision history, proposed saves and cached reads.</summary>
    public PowerPointPresentationSession(CellBridgeDocumentSession documentSession,
        long maxSessionBytes = OfficePackageLimits.DefaultSessionBytes)
    {
        _session = new(documentSession, maxSessionBytes, PowerPointPresentation.OpenSnapshot,
            static (model, available) => model.TryCache(available));
        _document = documentSession;
        _versionPrefix = MakeVersionPrefix(documentSession);
    }

    public string Revision => _session.Revision;
    public bool HasPendingCommit => _session.HasPendingCommit;

    public Task<string> SyncAsync(CancellationToken cancellationToken = default) =>
        InSessionAsync(async () =>
        {
            var revision = await _session.SyncAsync(cancellationToken).ConfigureAwait(false);
            _writeRequiringRefresh = null;
            return revision;
        }, cancellationToken);

    public IReadOnlyList<PowerPointSlide> ListSlides() =>
        _session.Read(presentation => presentation.ListSlides());

    public PowerPointSlide ReadSlide(uint slideId) =>
        _session.Read(presentation => presentation.ReadSlide(slideId));

    /// <summary>Compares two retained revisions. Throws if either revision is unavailable.</summary>
    public IReadOnlyList<PowerPointSlideChange> ComputeDiff(string beforeRevision, string afterRevision,
        int maxChanges = 1000) =>
        _session.Diff(beforeRevision, afterRevision, maxChanges, (before, after) =>
            before.Diff(after).Take(maxChanges).ToArray());

    public Task<OfficeWriteResult> ApplyAsync(PowerPointEdit edit, string baseRevision,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(edit);
        return InSessionAsync(() =>
        {
            if (_writeRequiringRefresh is not null)
                throw new InvalidOperationException("Sync and inspect the presentation before editing.");
            return TrackWriteAsync(_session.ApplyAsync(baseRevision, (original, latest) =>
            {
                var result = PowerPointPresentation.MergeForSession(original, latest, edit);
                return result.Conflict is null
                    ? new(result.Package, [], result.AddedSlideId)
                    : new(null, [result.Conflict!]);
            }, cancellationToken));
        }, cancellationToken);
    }

    /// <summary>Replays the unresolved proposal with its original base revision and package.</summary>
    public Task<OfficeWriteResult> RetryPendingCommitAsync(CancellationToken cancellationToken = default) =>
        InSessionAsync(() =>
        {
            if (_hasPendingOperation)
                throw new InvalidOperationException("Retry the pending command using RetryPendingOperationAsync.");
            return TrackWriteAsync(_session.RetryPendingCommitAsync(cancellationToken));
        }, cancellationToken);
}
