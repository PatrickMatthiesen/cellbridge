using System.Text.Json.Serialization;

namespace CellBridge.Lists;

[JsonConverter(typeof(JsonStringEnumConverter<ListRecordBatchOperationKind>))]
public enum ListRecordBatchOperationKind
{
    [JsonStringEnumMemberName("patch")]
    Patch = 1,
    [JsonStringEnumMemberName("delete")]
    Delete = 2,
}

public sealed record ListRecordBatchOperation(Guid RecordId, long ExpectedRevision,
    ListRecordBatchOperationKind Operation, IReadOnlyList<FieldChange>? Changes = null);

public sealed record ListRecordBatchRequest(long SchemaVersion, IReadOnlyList<ListRecordBatchOperation> Operations)
{
    public const int MaxOperations = 32;
}

public sealed record ListRecordBatchItem(Guid RecordId, ListRecordBatchOperationKind Operation, long Revision);

public sealed record ListRecordBatchResult(long SchemaVersion, IReadOnlyList<ListRecordBatchItem> Operations);

/// <summary>Optional atomic, ordered patches and deletes of distinct existing records in one list.</summary>
public interface IListRecordBatchMutations
{
    Task<ListRecordBatchResult> ApplyRecordBatchAsync(ListActor actor, Guid workspaceId, Guid listId,
        ListRecordBatchRequest request, CancellationToken ct = default);
}
