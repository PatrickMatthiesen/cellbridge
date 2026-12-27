namespace CellBridge.Lists;

public sealed record ListLifecycleRequest(long ExpectedSchemaVersion, long ExpectedLifecycleVersion);

public sealed record ArchivedList(Guid Id, string Name, long SchemaVersion, long LifecycleVersion,
    DateTimeOffset ArchivedUtc);

public sealed record ArchivedListPage(IReadOnlyList<ArchivedList> Lists, string? Continuation);

/// <summary>Optional design-authorized archive and recovery of complete lists.</summary>
public interface IListArchive
{
    Task<ArchivedList> ArchiveListAsync(ListActor actor, Guid workspaceId, Guid listId,
        ListLifecycleRequest request, CancellationToken ct = default);
    Task<ArchivedListPage> GetArchivedListsPageAsync(ListActor actor, Guid workspaceId,
        string? continuation = null, int candidateLimit = 256, CancellationToken ct = default);
    Task<ListDefinition> RestoreListAsync(ListActor actor, Guid workspaceId, Guid listId,
        ListLifecycleRequest request, CancellationToken ct = default);
}
