namespace CellBridge.Lists.PostgreSql;

public sealed partial class PostgreSqlListEngine : IListArchive
{
    public Task<ArchivedList> ArchiveListAsync(ListActor actor, Guid workspaceId, Guid listId,
        ListLifecycleRequest request, CancellationToken ct = default) =>
        _engine.ArchiveListAsync(actor, workspaceId, listId, request, ct);

    public Task<ArchivedListPage> GetArchivedListsPageAsync(ListActor actor, Guid workspaceId,
        string? continuation = null, int candidateLimit = 256, CancellationToken ct = default) =>
        _engine.GetArchivedListsPageAsync(actor, workspaceId, continuation, candidateLimit, ct);

    public Task<ListDefinition> RestoreListAsync(ListActor actor, Guid workspaceId, Guid listId,
        ListLifecycleRequest request, CancellationToken ct = default) =>
        _engine.RestoreListAsync(actor, workspaceId, listId, request, ct);
}
