namespace CellBridge.Lists;

/// <summary>Reads the current schema after authorizing both list reads and writes.</summary>
public interface IListWriteDefinitionReader
{
    Task<ListDefinition> GetWriteDefinitionAsync(ListActor actor, Guid workspaceId, Guid listId,
        CancellationToken ct = default);
}

/// <summary>Provides a version for detecting concurrent changes across multiple query transactions.</summary>
public interface IListExportVersionProvider
{
    /// <summary>
    /// Authorizes reads of an active list and returns an equality token that changes on every committed
    /// record mutation, schema change, or archive/restore cycle. Providers may also change the token for
    /// other workspace operations.
    /// </summary>
    Task<string> GetExportVersionAsync(ListActor actor, Guid workspaceId, Guid listId,
        CancellationToken ct = default);
}
