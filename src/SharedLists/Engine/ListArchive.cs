using Microsoft.EntityFrameworkCore;

#if CELLBRIDGE_SQLSERVER
namespace CellBridge.Lists.SqlServer;
#else
namespace CellBridge.Lists.PostgreSql;
#endif

internal sealed partial class EfListEngine : IListArchive
{
    public async Task<ArchivedListPage> GetArchivedListsPageAsync(ListActor actor, Guid workspaceId,
        string? continuation = null, int candidateLimit = 256, CancellationToken ct = default)
    {
        ValidateActor(actor);
        if (workspaceId == Guid.Empty) throw Validation("A workspace ID is required.");
        if (candidateLimit is < 1 or > 256) throw Validation("The candidate page size must be between 1 and 256.");
        var after = continuation is null ? (Guid?)null
            : UnprotectContinuation(continuation, actor, workspaceId, archived: true).AfterCandidateId;

        var authorization = await AuthorizeOperationAsync(actor, workspaceId, [], ct);
        if (authorization is null)
        {
            return await InTransactionAsync(workspaceId, false, null, async (db, _, _) =>
            {
                await AuthorizeMemberAsync(db, workspaceId, actor.Subject, ct, null);
                var designers = GrantsFor(db, actor.Subject).Where(grant =>
                    (grant.Access & (int)ListAccess.Design) != 0);
                var rows = await ReadArchiveSummariesAsync(ListCandidates(db, workspaceId, after, archived: true)
                    .Where(list => designers.Any(grant => grant.WorkspaceId == list.WorkspaceId &&
                                                          grant.ListId == list.ListId))
                    .Take(candidateLimit + 1), ct);
                return new ArchivedListPage(rows.Take(candidateLimit).ToArray(), rows.Count > candidateLimit
                    ? ProtectContinuation(actor, workspaceId, rows[candidateLimit - 1].Id, archived: true) : null);
            }, ct);
        }

        var candidates = await ReadCandidateIdsAsync(actor.Subject, workspaceId, after, candidateLimit + 1,
            authorization, ct, archived: true);
        var scanned = candidates.Take(candidateLimit).ToArray();
        var (allowed, admitted) = await AuthorizeCandidatesAsync(actor, workspaceId, scanned,
            ListAuthorizationAction.Design, authorization, ct);
        return await InTransactionAsync(workspaceId, false, admitted, async (db, _, _) =>
        {
            await AuthorizeMemberAsync(db, workspaceId, actor.Subject, ct, admitted);
            IReadOnlyList<ArchivedList> rows = allowed.Count == 0 ? [] :
                await ReadArchiveSummariesAsync(ListCandidates(db, workspaceId, after, archived: true)
                    .Where(row => allowed.Contains(row.ListId)), ct);
            return new ArchivedListPage(rows, candidates.Count > candidateLimit
                ? ProtectContinuation(actor, workspaceId, scanned[^1], archived: true) : null);
        }, ct);
    }

    private static Task<List<ArchivedList>> ReadArchiveSummariesAsync(IQueryable<ListRow> lists, CancellationToken ct) =>
        lists.Select(row => new ArchivedList(row.ListId, row.Name, row.SchemaVersion, row.LifecycleVersion,
            row.ArchivedUtc!.Value)).ToListAsync(ct);

    public Task<ArchivedList> ArchiveListAsync(ListActor actor, Guid workspaceId, Guid listId,
        ListLifecycleRequest request, CancellationToken ct = default) =>
        ChangeListLifecycleAsync(actor, workspaceId, listId, request, archive: true,
            (_, row) => Task.FromResult(new ArchivedList(row.ListId, row.Name, row.SchemaVersion,
                row.LifecycleVersion, row.ArchivedUtc!.Value)), ct);

    public Task<ListDefinition> RestoreListAsync(ListActor actor, Guid workspaceId, Guid listId,
        ListLifecycleRequest request, CancellationToken ct = default) =>
        ChangeListLifecycleAsync(actor, workspaceId, listId, request, archive: false, async (db, row) =>
        {
            var json = await db.ListSchemas.AsNoTracking().Where(schema => schema.WorkspaceId == workspaceId &&
                schema.ListId == listId && schema.SchemaVersion == row.SchemaVersion)
                .Select(schema => schema.Definition).SingleOrDefaultAsync(ct) ?? throw InvalidPublication();
            return ListJson.Deserialize<ListDefinition>(json) with { LifecycleVersion = row.LifecycleVersion };
        }, ct);

    private async Task<T> ChangeListLifecycleAsync<T>(ListActor actor, Guid workspaceId, Guid listId,
        ListLifecycleRequest request, bool archive, Func<ListDbContext, ListRow, Task<T>> result, CancellationToken ct)
    {
        ValidateActor(actor);
        if (workspaceId == Guid.Empty || listId == Guid.Empty) throw Validation("Workspace and list IDs are required.");
        if (request is null || request.ExpectedSchemaVersion < 1 || request.ExpectedLifecycleVersion < 1)
            throw Validation("Positive expected schema and lifecycle versions are required.");

        var authorization = await AuthorizeOperationAsync(actor, workspaceId,
            [(listId, ListAuthorizationAction.Design)], ct);
        // All ordinary operations hold this workspace lock in shared mode. Exclusive
        // admission orders the transition against writes and cross-list references.
        return await InTransactionAsync(workspaceId, true, authorization, async (db, connection, transaction) =>
        {
            await AuthorizeMemberAsync(db, workspaceId, actor.Subject, ct, authorization);
            var matching = db.Lists.AsNoTracking().Where(row => row.WorkspaceId == workspaceId && row.ListId == listId);
            var designers = GrantsFor(db, actor.Subject).Where(grant =>
                (grant.Access & (int)ListAccess.Design) != 0);
            var permitted = authorization is null
                ? matching.Where(row => designers.Any(grant => grant.WorkspaceId == row.WorkspaceId &&
                                                                grant.ListId == row.ListId))
                : matching;
            var previous = await permitted.SingleOrDefaultAsync(ct) ?? throw NotFound();
            if (previous.SchemaVersion != request.ExpectedSchemaVersion ||
                previous.LifecycleVersion != request.ExpectedLifecycleVersion ||
                (previous.ArchivedUtc is null) != archive)
                throw Conflict("The list schema or archive state changed.");
            if (previous.LifecycleVersion == long.MaxValue) throw Limit("The list has no remaining lifecycle versions.");

            var references = db.RecordReferences.Where(row => row.WorkspaceId == workspaceId);
            var otherLists = db.Lists.Where(row => row.WorkspaceId == workspaceId && row.ListId != listId);
            if (archive)
            {
                if (await references.AnyAsync(edge => edge.TargetListId == listId &&
                    otherLists.Any(list => list.ListId == edge.SourceListId && list.ArchivedUtc == null), ct))
                    throw Conflict("Another active list has records that reference this list.");
            }
            else if (await references.AnyAsync(edge => edge.SourceListId == listId &&
                otherLists.Any(list => list.ListId == edge.TargetListId && list.ArchivedUtc != null), ct))
                throw Conflict("Restore the archived lists referenced by this list first.");

            DateTimeOffset? archivedUtc = archive ? await ClockAsync(db, ct) : null;
            var version = previous.LifecycleVersion + 1;
            if (await matching.Where(row => row.SchemaVersion == request.ExpectedSchemaVersion &&
                row.LifecycleVersion == request.ExpectedLifecycleVersion && (row.ArchivedUtc == null) == archive)
                .ExecuteUpdateAsync(setters => setters.SetProperty(row => row.ArchivedUtc, archivedUtc)
                    .SetProperty(row => row.LifecycleVersion, version), ct) != 1)
                throw Conflict("The list schema or archive state changed.");

            await AuditAsync(db, connection, transaction, workspaceId, actor.Subject,
                archive ? "list.archive" : "list.restore", listId, null, version, [], false, ct);
            var persisted = await matching.SingleAsync(ct);
            if (persisted.SchemaVersion != previous.SchemaVersion || persisted.Name != previous.Name ||
                persisted.LifecycleVersion != version || persisted.ArchivedUtc != archivedUtc)
                throw InvalidPublication();
            return await result(db, persisted);
        }, ct, mutation: true);
    }
}
