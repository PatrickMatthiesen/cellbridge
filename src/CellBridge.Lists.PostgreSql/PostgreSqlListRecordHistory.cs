namespace CellBridge.Lists.PostgreSql;

public sealed partial class PostgreSqlListEngine : IListRecordHistory
{
    public Task<RecordHistoryPage> GetRecordHistoryAsync(ListActor actor, Guid workspaceId, Guid listId,
        Guid recordId, long? beforeRevision = null, int? limit = null, CancellationToken ct = default) =>
        _engine.GetRecordHistoryAsync(actor, workspaceId, listId, recordId, beforeRevision, limit, ct);

    public Task<ListRecord> GetRecordRevisionAsync(ListActor actor, Guid workspaceId, Guid listId,
        Guid recordId, long revision, CancellationToken ct = default) =>
        _engine.GetRecordRevisionAsync(actor, workspaceId, listId, recordId, revision, ct);

    public Task<DeletedRecordPage> GetDeletedRecordsAsync(ListActor actor, Guid workspaceId, Guid listId,
        long? afterNumber = null, int? limit = null, CancellationToken ct = default) =>
        _engine.GetDeletedRecordsAsync(actor, workspaceId, listId, afterNumber, limit, ct);

    public Task<ListRecord> RestoreRecordAsync(ListActor actor, Guid workspaceId, Guid listId,
        Guid recordId, RestoreRecordRequest request, CancellationToken ct = default) =>
        _engine.RestoreRecordAsync(actor, workspaceId, listId, recordId, request, ct);
}
