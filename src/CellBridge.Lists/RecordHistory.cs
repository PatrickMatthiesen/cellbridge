namespace CellBridge.Lists;

public sealed record RecordRevision(long Revision, long SchemaVersion, DateTimeOffset ModifiedUtc, string ModifiedBy);
public sealed record RecordHistoryPage(long CurrentRevision, bool IsDeleted, IReadOnlyList<RecordRevision> Revisions,
    long? NextBeforeRevision);
public sealed record DeletedListRecord(Guid Id, long Number, long Revision, DateTimeOffset DeletedUtc, string DeletedBy);
public sealed record DeletedRecordPage(IReadOnlyList<DeletedListRecord> Records, long? NextAfterNumber);
public sealed record RestoreRecordRequest(long Revision, long ExpectedRevision, long SchemaVersion);

/// <summary>Optional record history, with current list read access required for every operation.</summary>
public interface IListRecordHistory
{
    Task<RecordHistoryPage> GetRecordHistoryAsync(ListActor actor, Guid workspaceId, Guid listId, Guid recordId,
        long? beforeRevision = null, int? limit = null, CancellationToken ct = default);
    Task<ListRecord> GetRecordRevisionAsync(ListActor actor, Guid workspaceId, Guid listId, Guid recordId,
        long revision, CancellationToken ct = default);
    Task<DeletedRecordPage> GetDeletedRecordsAsync(ListActor actor, Guid workspaceId, Guid listId,
        long? afterNumber = null, int? limit = null, CancellationToken ct = default);
    Task<ListRecord> RestoreRecordAsync(ListActor actor, Guid workspaceId, Guid listId, Guid recordId,
        RestoreRecordRequest request, CancellationToken ct = default);
}
