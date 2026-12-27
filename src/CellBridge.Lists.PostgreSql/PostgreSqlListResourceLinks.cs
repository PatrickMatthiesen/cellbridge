namespace CellBridge.Lists.PostgreSql;

public sealed partial class PostgreSqlListEngine : IListResourceLinks
{
    public Task<IReadOnlyList<ListResourceLinkResolution>> ResolveResourceLinksAsync(ListActor actor, Guid workspaceId,
        Guid listId, IReadOnlyList<ReferenceLookup> lookups, IListResourceLinkResolver? resolver,
        CancellationToken ct = default) =>
        _engine.ResolveResourceLinksAsync(actor, workspaceId, listId, lookups, resolver, ct);
}
