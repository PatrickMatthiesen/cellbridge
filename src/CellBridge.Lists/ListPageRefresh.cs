namespace CellBridge.Lists;

public enum ListPageRefreshStatus
{
    /// <summary>Keep the current server page and process any discussion invalidations.</summary>
    Unchanged,
    Reloaded,
    /// <summary>Clear the server view and load again from a fresh baseline.</summary>
    RebaselineRequired,
    /// <summary>Clear the server view and stop polling until access is available.</summary>
    AccessLost
}

/// <summary>Trusted host state for one caller, list and query window. Keep it server-side or protect it as a unit.</summary>
public sealed record ListPageRefreshCheckpoint(ListChangeCheckpoint Feed, long SchemaVersion, long LifecycleVersion);

/// <summary>A dirty row in this window. Supply its original revision and optionally its three-way merge inputs.</summary>
public sealed record ListPageRefreshDraft(Guid RecordId, long BaseRevision, MergeRequest? Edit = null);

/// <summary>An affected draft. DeleteObserved refers to the consumed feed, while InWindow refers to the new page.</summary>
public sealed record ListPageRefreshDraftImpact(Guid RecordId, bool InWindow, bool DeleteObserved,
    MergePreview? Preview = null, ListFailure? PreviewFailure = null);

/// <summary>Page contains server records when reloaded. Invalidation results carry no page, checkpoint or row details.</summary>
public sealed record ListPageRefreshResult(ListPageRefreshStatus Status, ListPageRefreshCheckpoint? Checkpoint,
    RecordPage? Page, IReadOnlyList<ListPageRefreshDraftImpact> AffectedDrafts,
    IReadOnlyList<Guid> InvalidatedDiscussions, bool HasMore);

public static class ListPageRefresh
{
    /// <summary>
    /// Read one change-feed batch and refresh at most one authorized query window.
    /// Pass a null checkpoint to baseline before loading. Reuse a checkpoint only for the same caller and query.
    /// </summary>
    public static async Task<ListPageRefreshResult> RefreshPageAsync(this IListEngine engine, ListActor actor,
        Guid workspaceId, Guid listId, ListQuery query, ListPageRefreshCheckpoint? checkpoint = null,
        IReadOnlyList<ListPageRefreshDraft>? drafts = null, int? changeLimit = null, ListLimits? limits = null,
        CancellationToken ct = default)
    {
        ArgumentNullException.ThrowIfNull(actor);
        ArgumentNullException.ThrowIfNull(query);
        ArgumentNullException.ThrowIfNull(engine);
        if (engine is not IListChangeFeed feed)
            throw new ListException(ListFailure.NotSupported, "The list engine does not support changes.");

        limits ??= new ListLimits();
        int maxChanges = Math.Min(100, limits.MaxPageSize);
        int size = changeLimit ?? Math.Min(50, maxChanges);
        if (size < 1 || size > maxChanges || query.Limit < 1 || query.Limit > limits.MaxPageSize ||
            drafts?.Count > limits.MaxPageSize)
            throw new ListException(ListFailure.Limit, "The refresh exceeds the change, page or draft count limit.");

        ct.ThrowIfCancellationRequested();
        if (checkpoint is not null && (!InScope(checkpoint.Feed) || checkpoint.SchemaVersion <= 0 ||
            checkpoint.LifecycleVersion < 0))
            return Invalidated(ListPageRefreshStatus.RebaselineRequired);

        try
        {
            ListChangePage changes;
            try
            {
                changes = await feed.ReadListChangesAsync(actor, workspaceId, listId, checkpoint?.Feed, size, ct);
            }
            catch (ListException exception) when (checkpoint is not null && exception.Failure == ListFailure.Validation)
            {
                // The feed rejects checkpoints from another actor or authorization scope.
                ct.ThrowIfCancellationRequested();
                return Invalidated(ListPageRefreshStatus.RebaselineRequired);
            }

            ct.ThrowIfCancellationRequested();
            if (changes.ResetRequired || changes.Checkpoint is not { } next || !InScope(next) ||
                changes.Changes.Count > size ||
                (checkpoint is null && (changes.Changes.Count != 0 || changes.HasMore)) ||
                (checkpoint is not null && (next.Scope != checkpoint.Feed.Scope ||
                    next.Position < checkpoint.Feed.Position ||
                    (changes.Changes.Count != 0 && next.Position == checkpoint.Feed.Position))) ||
                (changes.HasMore && changes.Changes.Count == 0))
                return Invalidated(ListPageRefreshStatus.RebaselineRequired);

            if (checkpoint is not null && changes.Changes.Count == 0)
                return new(ListPageRefreshStatus.Unchanged, checkpoint with { Feed = next }, null, [], [], false);

            var mutations = new Dictionary<Guid, ListChange>();
            var discussions = new HashSet<Guid>();
            foreach (var change in changes.Changes)
            {
                ct.ThrowIfCancellationRequested();
                if (change.RecordId is not { } id || id == Guid.Empty)
                    return Invalidated(ListPageRefreshStatus.RebaselineRequired);

                switch (change.Kind)
                {
                    case "record.create" or "record.update" or "record.restore" or "record.delete":
                        mutations[id] = change;
                        if (change.Kind == "record.delete") discussions.Add(id);
                        break;
                    case "record.discussion":
                        discussions.Add(id);
                        break;
                    // Schema publications and unknown kinds invalidate the current window.
                    default:
                        return Invalidated(ListPageRefreshStatus.RebaselineRequired);
                }
            }

            if (checkpoint is not null && mutations.Count == 0)
                return new(ListPageRefreshStatus.Unchanged, checkpoint with { Feed = next }, null, [],
                    [.. discussions], changes.HasMore);

            RecordPage page;
            try
            {
                page = await engine.QueryAsync(actor, workspaceId, listId, query, ct);
            }
            catch (ListException exception) when (checkpoint is not null && exception.Failure == ListFailure.Validation)
            {
                // A schema race or a missing/filtered-out keyset anchor can invalidate a previously valid query.
                ct.ThrowIfCancellationRequested();
                return Invalidated(ListPageRefreshStatus.RebaselineRequired);
            }

            ct.ThrowIfCancellationRequested();
            if (page.SchemaVersion <= 0 || page.LifecycleVersion < 0 ||
                (checkpoint is not null && (page.SchemaVersion != checkpoint.SchemaVersion ||
                    page.LifecycleVersion != checkpoint.LifecycleVersion)))
                return Invalidated(ListPageRefreshStatus.RebaselineRequired);
            if (page.Records.Count > query.Limit ||
                (page.NextRecordId is { } cursor && (page.Records.Count == 0 || page.Records[^1].Id != cursor)))
                return Invalidated(ListPageRefreshStatus.RebaselineRequired);

            var records = new Dictionary<Guid, ListRecord>(page.Records.Count);
            foreach (var record in page.Records)
            {
                ct.ThrowIfCancellationRequested();
                if (record.WorkspaceId != workspaceId || record.ListId != listId ||
                    record.Id == Guid.Empty || !records.TryAdd(record.Id, record))
                    return Invalidated(ListPageRefreshStatus.RebaselineRequired);
            }

            var impacts = new List<ListPageRefreshDraftImpact>();
            var draftIds = new HashSet<Guid>();
            ListDefinition? definition = null;
            foreach (var draft in drafts ?? [])
            {
                ct.ThrowIfCancellationRequested();
                if (draft is null || draft.RecordId == Guid.Empty || draft.BaseRevision <= 0 || !draftIds.Add(draft.RecordId))
                    throw new ListException(ListFailure.Validation, "Drafts require distinct record IDs and positive base revisions.");

                if (!records.TryGetValue(draft.RecordId, out var record))
                {
                    bool deleted = mutations.TryGetValue(draft.RecordId, out var change) &&
                        change.Kind == "record.delete" && change.Revision > draft.BaseRevision;
                    impacts.Add(new(draft.RecordId, false, deleted));
                    continue;
                }

                if (draft.Edit is { } edit && edit.SchemaVersion != page.SchemaVersion)
                {
                    impacts.Add(new(draft.RecordId, true, false, PreviewFailure: ListFailure.Conflict));
                    continue;
                }
                if (record.Revision == draft.BaseRevision) continue;
                if (draft.Edit is null)
                {
                    impacts.Add(new(draft.RecordId, true, false));
                    continue;
                }

                if (definition is null)
                {
                    definition = await engine.GetListAsync(actor, workspaceId, listId, ct);
                    ct.ThrowIfCancellationRequested();
                    if (definition.WorkspaceId != workspaceId || definition.Id != listId ||
                        definition.SchemaVersion != page.SchemaVersion ||
                        definition.LifecycleVersion != page.LifecycleVersion)
                        return Invalidated(ListPageRefreshStatus.RebaselineRequired);
                }

                try
                {
                    impacts.Add(new(draft.RecordId, true, false, ListMerge.Preview(definition, record, draft.Edit, limits)));
                }
                catch (ListException exception) when (exception.Failure is ListFailure.Validation or ListFailure.Limit)
                {
                    // A draft may be incomplete while the caller is still editing.
                    impacts.Add(new(draft.RecordId, true, false, PreviewFailure: exception.Failure));
                }
            }

            ct.ThrowIfCancellationRequested();
            return new(ListPageRefreshStatus.Reloaded, new(next, page.SchemaVersion, page.LifecycleVersion), page,
                impacts, [.. discussions], changes.HasMore);
        }
        catch (ListException exception) when (exception.Failure is ListFailure.NotFound or ListFailure.Forbidden)
        {
            ct.ThrowIfCancellationRequested();
            return Invalidated(ListPageRefreshStatus.AccessLost);
        }

        bool InScope(ListChangeCheckpoint? value) => value is not null && value.WorkspaceId == workspaceId &&
            value.ListId == listId && value.Position >= 0 && !string.IsNullOrEmpty(value.Scope);
    }

    private static ListPageRefreshResult Invalidated(ListPageRefreshStatus status) => new(status, null, null, [], [], false);
}
