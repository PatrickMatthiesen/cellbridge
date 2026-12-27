namespace CellBridge.Client.Word;

/// <summary>Reads Word revisions and applies edits through a caller-owned document session.</summary>
public sealed class WordDocumentSession
{
    private readonly OfficeRevisionSession<WordDocument> _session;

    /// <summary>Opens the current Word package and limits retained revision history, proposed saves and cached reads.</summary>
    public WordDocumentSession(CellBridgeDocumentSession documentSession,
        long maxSessionBytes = OfficePackageLimits.DefaultSessionBytes)
    {
        _session = new(documentSession, maxSessionBytes, WordDocument.OpenSnapshot,
            static (model, available) => model.TryCache(available));
    }

    public string Revision => _session.Revision;
    public bool HasPendingCommit => _session.HasPendingCommit;

    public Task<string> SyncAsync(CancellationToken cancellationToken = default) =>
        _session.SyncAsync(cancellationToken);

    public WordDocumentSummary GetSummary() => _session.Read(document => document.GetSummary());

    public IReadOnlyList<WordParagraph> ReadParagraphs(int startIndex = 0, int maxParagraphs = 1000) =>
        _session.Read(document => document.ReadParagraphs(startIndex, maxParagraphs));

    public IReadOnlyList<WordParagraph> ListHeadings() =>
        _session.Read(document => document.ListHeadings());

    /// <summary>Lists tracked changes in the current revision. Use the same revision when submitting a decision.</summary>
    public IReadOnlyList<WordTrackedChange> ListTrackedChanges() => _session.Read(document => document.ListTrackedChanges());

    /// <summary>Accepts or rejects a tracked change at the supplied document revision.</summary>
    /// <param name="source">The zero-based Word body block index, including tables.</param>
    /// <param name="id">The tracked change ID from <see cref="ListTrackedChanges"/>.</param>
    /// <param name="decision">Whether to accept or reject the change.</param>
    /// <param name="baseRevision">The revision at which the tracked change was listed.</param>
    /// <param name="cancellationToken">A token that cancels the operation.</param>
    public Task<OfficeWriteResult> ReviewAsync(int source, string id, WordReviewDecision decision, string baseRevision,
        CancellationToken cancellationToken = default)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(source);
        ArgumentException.ThrowIfNullOrWhiteSpace(id);
        if (decision is not (WordReviewDecision.Accept or WordReviewDecision.Reject))
            throw new ArgumentOutOfRangeException(nameof(decision));

        return _session.ApplyAsync(baseRevision, (original, _) =>
        {
            var package = WordEditingPackage.TryReview(original.Snapshot, source, id, decision);
            return package is null ? new(null, ["The tracked change is unavailable or cannot be reviewed."]) : new(package, []);
        }, cancellationToken, requireExactRevision: true);
    }

    /// <summary>Compares two retained revisions. Throws if either revision is unavailable.</summary>
    public WordDiffResult ComputeDiff(string beforeRevision, string afterRevision, int maxChanges = 1000) =>
        _session.Diff(beforeRevision, afterRevision, maxChanges,
            (before, after) => after.Diff(before, maxChanges));

    public Task<OfficeWriteResult> ApplyAsync(WordEdit edit, string baseRevision,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(edit);
        return _session.ApplyAsync(baseRevision, (original, latest) =>
        {
            var result = WordDocument.Merge(original, latest, [edit]);
            return new(result.Package, result.Conflicts.Select(conflict => conflict.Message).ToArray());
        }, cancellationToken);
    }

    /// <summary>Replays the unresolved proposal with its original base revision and package.</summary>
    public Task<OfficeWriteResult> RetryPendingCommitAsync(CancellationToken cancellationToken = default) =>
        _session.RetryPendingCommitAsync(cancellationToken);
}
