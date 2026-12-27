namespace CellBridge.Lists;

/// <summary>Trusted server-side position. Protect this value before handing it to a client.</summary>
public sealed record ListChangeCheckpoint(Guid WorkspaceId, Guid ListId, string Scope, long Position);

/// <summary>A committed record or schema mutation. No field values or audit identities are included.</summary>
public sealed record ListChange(string Kind, Guid? RecordId, long? Revision, DateTimeOffset CreatedUtc);

public sealed record ListChangePage(IReadOnlyList<ListChange> Changes, ListChangeCheckpoint? Checkpoint,
    bool HasMore, bool ResetRequired);

/// <summary>Optional change tracking for a single list under the caller's current read permissions.</summary>
public interface IListChangeFeed
{
    /// <summary>Pass null to establish a baseline before loading the current records.</summary>
    Task<ListChangePage> ReadListChangesAsync(ListActor actor, Guid workspaceId, Guid listId,
        ListChangeCheckpoint? checkpoint = null, int? limit = null, CancellationToken ct = default);
}
