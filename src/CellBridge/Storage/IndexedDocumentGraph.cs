using System.Collections.Immutable;
using System.Text.Json.Serialization;
using CellBridge.FssHttpB;

namespace CellBridge.Storage.Abstractions;

public sealed record IndexedGraphScope(Guid ResourceId, long LifecycleGeneration, int TargetPartition);
public sealed record IndexedCellId(ExtendedId LongId, ExtendedId ShortId);
public enum IndexedMappingKind { Manifest, Cell, Revision }
public sealed record IndexedMappingKey(IndexedMappingKind Kind, IndexedCellId? Cell = null, ExtendedId? Revision = null);
public sealed record IndexedStorageMapping(IndexedGraphScope Scope, ExtendedId StorageIndex,
    IndexedMappingKey Key, ExtendedId Target, SerialId Serial);
public sealed record IndexedMappingValue(ExtendedId Target, SerialId Serial);
public sealed record IndexedMappingChange(IndexedMappingKey Key, IndexedMappingValue? Value);
public sealed record IndexedRevisionRoot(ExtendedId Root, ExtendedId Object);
public sealed record IndexedStorageRoot(ExtendedId Root, IndexedCellId Cell);
public sealed record IndexedStorageManifest(IndexedGraphScope Scope, ExtendedId ElementId,
    Guid Schema, ImmutableArray<IndexedStorageRoot> Roots);
public sealed record IndexedCellManifest(IndexedGraphScope Scope, ExtendedId ElementId, ExtendedId RevisionId);
public sealed record IndexedRevisionManifest(IndexedGraphScope Scope, ExtendedId ElementId,
    ExtendedId RevisionId, ExtendedId BaseRevisionId, ImmutableArray<IndexedRevisionRoot> Roots,
    ImmutableArray<ExtendedId> ObjectGroups);

/// <summary>ObjectPartitionId is the object's partition, not the outer target partition.</summary>
public sealed record IndexedObjectDefinition(IndexedGraphScope Scope, ExtendedId GroupElement,
    int Ordinal, ExtendedId ObjectId, ulong ObjectPartitionId,
    ImmutableArray<ExtendedId> ObjectReferences, ImmutableArray<IndexedCellId> CellReferences,
    ExtendedId? BlobElement = null)
{
    /// <summary>Digest of declaration, ordered references and raw content; excludes the owning group identity.</summary>
    public required string DefinitionDigest { get; init; }
    /// <summary>FSSHTTPD intermediate or leaf node RepresentedDataSize when parsed from partition-1 inline content.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public ulong? NodeRepresentedDataSize { get; init; }
    /// <summary>Kind of the candidate node parsed from inline content.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public ObjectGroupPayloadKind? NodeKind { get; init; }
    /// <summary>True when partition-1 inline content begins with an FSSHTTPD node header that fails parsing.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool NodeMalformed { get; init; }
    /// <summary>Byte offset of raw inline object content within the owning ObjectGroup element payload.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public int? InlineContentOffset { get; init; }
    /// <summary>Byte length of raw inline object content within the owning ObjectGroup element payload.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public int? InlineContentLength { get; init; }
    /// <summary>Lowercase hex SHA-256 of raw inline object content.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? InlineContentSha256 { get; init; }
}

/// <summary>Indexed content slice and digest for an ObjectDataBLOBDataElementData element.</summary>
public sealed record IndexedBlobMetadata(IndexedGraphScope Scope, ExtendedId ElementId,
    int DataOffset, int DataLength, string DataSha256)
{
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public ulong? NodeRepresentedDataSize { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public ObjectGroupPayloadKind? NodeKind { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool NodeMalformed { get; init; }
}
public sealed record IndexedBindingKey(IndexedGraphScope Scope, IndexedCellId Cell,
    ExtendedId ObjectId, ulong ObjectPartitionId);
public sealed record IndexedObjectBinding(IndexedBindingKey Key, ExtendedId GroupElement, int ObjectOrdinal);
public sealed record IndexedBindingChange(IndexedBindingKey Key, IndexedObjectBinding? Value);

/// <summary>Effective difference from the preceding published map, including branch reversions and removals.</summary>
public sealed record IndexedBindingDelta(IndexedGraphScope Scope, long PreviousSequence, long Sequence,
    ImmutableArray<IndexedBindingChange> Changes, long EncodedBytes);
public sealed record IndexedGraphCheckpoint(IndexedGraphScope Scope, long Sequence,
    ImmutableArray<IndexedObjectBinding> Bindings, long EncodedBytes);
public sealed record IndexedCheckpointPolicy(int MaxReplayChanges = 128, long MaxReplayBytes = 1024 * 1024)
{
    public static IndexedCheckpointPolicy Default { get; } = new();
    public void Validate()
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxReplayChanges);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxReplayBytes);
    }
}

public sealed record IndexedReplayPosition(long CheckpointSequence, int Changes, long Bytes);

/// <summary>Indexed metadata access. Every lookup is scoped to one document incarnation and partition.</summary>
public interface IIndexedGraphSource
{
    ValueTask<IndexedStorageMapping?> FindMappingAsync(IndexedGraphScope scope, ExtendedId storageIndex,
        IndexedMappingKey key, CancellationToken cancellationToken = default);
    ValueTask<IndexedRevisionManifest?> ReadRevisionAsync(IndexedGraphScope scope, ExtendedId manifest,
        CancellationToken cancellationToken = default);
    ValueTask<ImmutableArray<IndexedObjectDefinition>> ReadGroupAsync(IndexedGraphScope scope, ExtendedId group,
        CancellationToken cancellationToken = default);
}

/// <summary>Optional coherent lookup of immutable object metadata for an exact set of groups.</summary>
public interface IIndexedGroupBatchSource
{
    /// <summary>Each requested group maps to its ordered definitions, an empty array for an empty group, or a default array if missing.</summary>
    ValueTask<IReadOnlyDictionary<ExtendedId, ImmutableArray<IndexedObjectDefinition>>> ReadGroupsAsync(
        IndexedGraphScope scope, IReadOnlyCollection<ExtendedId> groups, CancellationToken cancellationToken = default);
}

/// <summary>Targeted immutable lookups for save preparation and selected mapping reads for queries.</summary>
public interface IIndexedSaveSource : IIndexedGraphSource
{
    ValueTask<ImmutableArray<GraphElementState>> ReadElementsAsync(IndexedGraphScope scope,
        IReadOnlyCollection<ExtendedId> ids, CancellationToken cancellationToken = default);
    /// <summary>Indexed BLOB payload slices and digests for ObjectDataBLOBDataElementData elements.</summary>
    ValueTask<ImmutableArray<IndexedBlobMetadata>> ReadBlobMetadataAsync(IndexedGraphScope scope,
        IReadOnlyCollection<ExtendedId> ids, CancellationToken cancellationToken = default);
    /// <summary>Visibility of requested immutable identities at the exact prepared partition publication.</summary>
    ValueTask<ImmutableArray<ExtendedId>> ReadVisibleElementIdsAsync(IndexedGraphScope scope, long publicationSequence,
        IReadOnlyCollection<ExtendedId> elementIds, CancellationToken cancellationToken = default);
    ValueTask<ImmutableArray<IndexedStorageMapping>> ReadMappingClaimsAsync(IndexedGraphScope scope,
        IReadOnlyCollection<SerialId> serials, CancellationToken cancellationToken = default);
    /// <summary>Full selected mapping enumeration for query/export, never routine save preparation.</summary>
    ValueTask<ImmutableArray<IndexedStorageMapping>> ReadMappingsAsync(IndexedGraphScope scope,
        long publicationSequence, CancellationToken cancellationToken = default);
}

public sealed record IndexedResolvedCell(IndexedGraphScope Scope, IndexedCellId Cell, ExtendedId Revision,
    ImmutableArray<IndexedRevisionRoot> Roots, ImmutableArray<IndexedObjectBinding> Bindings);

public sealed record IndexedElementMetadata
{
    public ExtendedId? ObjectGroupElement { get; init; }
    public ImmutableArray<IndexedStorageMapping> Mappings { get; init; } = [];
    public IndexedStorageManifest? StorageManifest { get; init; }
    public IndexedCellManifest? CellManifest { get; init; }
    public IndexedRevisionManifest? Revision { get; init; }
    public ImmutableArray<IndexedObjectDefinition> Objects { get; init; } = [];
    public IndexedBlobMetadata? BlobMetadata { get; init; }
}
