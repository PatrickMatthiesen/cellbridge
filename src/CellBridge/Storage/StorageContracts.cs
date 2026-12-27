using System.Collections.Immutable;
using System.Text.Json.Serialization;

namespace CellBridge.Storage.Abstractions;

public sealed record StorageCapabilities(bool Durable, bool SharedState, bool SharedContent);
public sealed record ContentHandle(string Key, long Length, string Sha256);
public sealed record ExtendedId(uint Value, Guid Guid);
public sealed record SerialId(Guid Guid, ulong Value);
public sealed record PartitionIdentity(ExtendedId StorageManifest, ExtendedId CellManifest,
    ExtendedId RevisionManifest, ExtendedId ObjectGroup, ExtendedId ObjectDataBlob,
    ExtendedId Object, ExtendedId Revision, ExtendedId CellLong, ExtendedId CellShort, Guid SerialGuid);
public sealed record GraphElementState(ExtendedId Id, uint Type, SerialId Serial, ContentHandle Payload)
{
    public required ImmutableArray<SerialId> MappingSerials { get; init; }
}
public sealed record PartitionState(int Kind, PartitionIdentity Identity, ulong Knowledge,
    ContentHandle Content, ExtendedId? StorageIndex, GraphElementCollection Elements,
    ImmutableArray<byte> InlineContent = default);
public sealed record EditorState(Guid ClientId, string? UserName, DateTime JoinedUtc,
    DateTime LastSeenUtc, DateTime ExpiresUtc, int TimeoutSeconds, bool AsEditor, int EditorNumber,
    ImmutableDictionary<string, ImmutableArray<byte>> Metadata, SubjectIdentity? Owner = null);
public sealed record LeaseState(string Id, string? Client, DateTime ExpiresUtc, int Kind, string? SchemaId,
    string? OwnerSubject = null)
{
    // Older persisted leases have only an expiry and deserialize with null.
    public int? TimeoutSeconds { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool BrowserRefreshPending { get; init; }
}
public sealed record LastDeletedCoauthorSessionState(string Client, string SchemaId, string OwnerSubject);
public sealed record CoordinationState(string? SchemaId, ImmutableArray<LeaseState> SchemaOwners,
    LeaseState? Exclusive, long Generation)
{
    public const int MaxCoauthorSessionParticipants = 128;
    public HostLease? HostLock { get; init; }
    public ImmutableArray<string> CoauthorClients { get; init; } = [];
    public bool CoauthorTransitionPending { get; init; }
    public LastDeletedCoauthorSessionState? LastDeletedCoauthorSession { get; init; }
    public ImmutableArray<LastDeletedCoauthorSessionState> DeletedCoauthorParticipants { get; init; } = [];
    public static CoordinationState Empty { get; } = new(null, [], null, 0);
}
public sealed record SaveReceipt(string OperationKey, string Digest, uint ContentVersion,
    ContentHandle? Response, string? OwnerSubject = null)
{
    /// <summary>Legacy receipts default to the file partition and its content-version semantics.</summary>
    public int PartitionKind { get; init; }
    public ExtendedId? AcceptedStorageIndex { get; init; }
    public long LifecycleGeneration { get; init; } = 1;
}

/// <summary>An immutable publication. Access is always evaluated against the current document.</summary>
public sealed record DocumentRevision(Guid ResourceId, long LifecycleGeneration, ulong RevisionNumber,
    uint ContentVersion, DateTime CreatedUtc, SubjectIdentity Author, ContentHandle Content,
    ImmutableArray<PartitionState> Partitions);
public sealed record RestoreReceipt(long LifecycleGeneration, string OwnerSubject, string OperationKey,
    string Digest, ulong RevisionNumber);
public sealed record WholeFileSaveReceipt(long LifecycleGeneration, string OwnerSubject, string OperationKey,
    string Digest, ulong RevisionNumber);

/// <summary>One detached state version. Referenced content is immutable; reclamation requires quiescent maintenance.</summary>
public sealed record DocumentState(int FormatVersion, Guid ResourceId, string Path, string PathKey,
    DateTime CreatedUtc, DateTime ModifiedUtc, uint ContentVersion, long StateVersion,
    ContentHandle Content, ImmutableArray<PartitionState> Partitions,
    ImmutableArray<EditorState> Editors, CoordinationState Coordination,
    ImmutableArray<SaveReceipt> Receipts)
{
    public const int CurrentFormat = 2;
    /// <summary>Incarnation of a host path. Prepared mutations must retain and revalidate this value.</summary>
    public long LifecycleGeneration { get; init; } = 1;
    public bool IsDeleted { get; init; }
    public long? DeletedFromStateVersion { get; init; }
    public Guid? ReplacedBy { get; init; }
    public ExternalPublicationState? Publication { get; init; }
    public DocumentSecurity Security { get; init; } = DocumentSecurity.Empty;
    public ImmutableArray<DocumentRevision> Revisions { get; init; } = [];
    public ImmutableArray<string> RetiredPathKeys { get; init; } = [];
    public ImmutableArray<RestoreReceipt> RestoreReceipts { get; init; } = [];
    public ImmutableArray<WholeFileSaveReceipt> WholeFileSaveReceipts { get; init; } = [];
    public string Etag => $"\"{{{ResourceId.ToString("D").ToUpperInvariant()}}},{ContentVersion}\"";
}

/// <summary>Metadata only; listing does not fetch package or graph bytes.</summary>
public sealed record DocumentSummary(Guid ResourceId, string Path, long Length,
    uint ContentVersion, DateTime ModifiedUtc, int ActiveEditors)
{
    public DocumentSecurity Security { get; init; } = DocumentSecurity.Empty;
    /// <summary>The stored length describes an online OneNote graph. A standalone export can differ in size or be unavailable.</summary>
    public bool IsOneNoteOnline { get; init; }
    public int PendingDeliveryCount { get; init; }
    public string? DeliveryBlock { get; init; }
}

/// <summary>Content writes must satisfy the store's declared persistence guarantees before their handles can be published.</summary>
public interface IContentStore
{
    bool Durable { get; }
    bool Shared { get; }
    ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default);
    ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default);
}

public sealed class StorageUnavailableException(string message, Exception? inner = null) : IOException(message, inner);
public sealed class StorageCorruptionException(string message, Exception? inner = null) : IOException(message, inner);

/// <summary>The selected state and binary stores, with guarantees for their complete configuration.</summary>
public sealed class StorageProvider(IDocumentRepository documents, IContentStore content, StorageLimits? limits = null)
{
    public IDocumentRepository Documents { get; } = documents;
    public IDocumentPackageReader Packages => PackageReader(async (package, ct) =>
    {
        var selected = await Documents.ReadRevisionAsync(package.ResourceId, package.RevisionNumber, ct)
            ?? throw new StorageCorruptionException("The package document does not exist.");
        if (IsPrunedRevision(selected, package)) throw new KeyNotFoundException("The requested version does not exist.");
        if (selected.Revision?.Package != package) throw new StorageCorruptionException("The package does not match its immutable revision.");
        return await ReadSelectedPackageBindingsAsync(package, ct);
    });
    public StorageLimits Limits { get; } = limits ?? new StorageLimits();
    public IContentStore Content { get; } = content;
    public StorageCapabilities Capabilities { get; } = new(documents.Durable && content.Durable,
        documents.Shared, content.Shared);

    // The caller already selected this exact descriptor from a head, revision or delivery record.
    internal ValueTask<Stream> OpenSelectedPackageAsync(DocumentHead owner, DocumentPackage package, CancellationToken ct,
        bool includeZipIndex = true, long? maxSelectedElementBytes = null)
    {
        if (package.ResourceId != owner.ResourceId || package.LifecycleGeneration != owner.LifecycleGeneration)
            throw new StorageCorruptionException("The selected package belongs to another document incarnation.");
        return PackageReader(ReadSelectedPackageBindingsAsync, includeZipIndex, maxSelectedElementBytes)
            .OpenReadAsync(package, ct);
    }

    private static bool IsPrunedRevision(DocumentRevisionSelection selected, DocumentPackage package) =>
        selected.Revision is null && selected.Current.LifecycleGeneration == package.LifecycleGeneration &&
        package.RevisionNumber <= selected.Current.PrunedThroughRevision;

    private async ValueTask<IReadOnlyList<IndexedObjectBinding>> ReadSelectedPackageBindingsAsync(DocumentPackage package, CancellationToken ct)
    {
        // Retention can remove the application row after selection. The logical graph root remains addressable.
        var request = new PartitionReadRequest(0) { StorageIndex = package.Root.StorageIndex, IncludeBindings = true };
        var partition = await Documents.ReadPartitionAsync(package.ResourceId, request, ct);
        if (partition is null)
        {
            // Providers require a retained revision number to select a partition on a deleted document.
            var selected = await Documents.ReadRevisionAsync(package.ResourceId, package.RevisionNumber, ct);
            if (selected is { Current.IsDeleted: true })
            {
                if (IsPrunedRevision(selected, package)) throw new KeyNotFoundException("The requested version does not exist.");
                if (selected.Revision?.Package == package)
                    partition = await Documents.ReadPartitionAsync(package.ResourceId, request with { RevisionNumber = package.RevisionNumber }, ct);
            }
        }
        if (partition is null) throw new StorageCorruptionException("The package bindings do not exist.");
        if (partition.Current.ResourceId != package.ResourceId || partition.Current.LifecycleGeneration != package.LifecycleGeneration ||
            partition.Partition.Kind != 0 || partition.Partition.StorageIndex != package.Root.StorageIndex)
            throw new StorageCorruptionException("The package bindings do not match its immutable graph root.");
        return partition.Bindings;
    }

    private IDocumentPackageReader PackageReader(
        Func<DocumentPackage, CancellationToken, ValueTask<IReadOnlyList<IndexedObjectBinding>>> readBindings,
        bool includeZipIndex = true, long? maxSelectedElementBytes = null) =>
        new GraphDocumentPackageReader(async (package, ct) =>
        {
            var bindings = await readBindings(package, ct);
            return await IndexedDocumentGraph.LoadPackageChunkMapAsync(package.Root, bindings, Documents, Limits, ct);
        }, Content, Limits.MaxDocumentBytes, Limits.MaxObjectBytes,
        includeZipIndex ? (package, ct) => Documents.ReadPackageIndexAsync(
            package.ResourceId, package.LifecycleGeneration, package.PackageDigest, ct) : null)
        {
            MaxSelectedElementBytes = maxSelectedElementBytes,
            WasPruned = async (package, ct) =>
                await Documents.ReadRevisionAsync(package.ResourceId, package.RevisionNumber, ct) is { } selected &&
                selected.Current.ResourceId == package.ResourceId && IsPrunedRevision(selected, package),
        };

    public void Require(bool durable, bool multipleInstances)
    {
        Limits.Validate();
        if (durable && !Capabilities.Durable)
            throw new InvalidOperationException("This storage configuration does not preserve saved changes after a restart.");
        if (multipleInstances && (!Capabilities.SharedState || !Capabilities.SharedContent))
            throw new InvalidOperationException("Multiple service instances require shared state and shared content.");
    }

    /// <summary>Checks the selected configuration, including a bounded content write/read probe.</summary>
    public async ValueTask CheckHealthAsync(CancellationToken cancellationToken = default)
    {
        await Documents.CheckHealthAsync(cancellationToken);
        using var source = new MemoryStream(new byte[] { 67, 66 });
        var handle = await Content.WriteAsync(source, cancellationToken);
        var bytes = await Content.ReadVerifiedAsync(handle, 2, cancellationToken);
        if (!bytes.SequenceEqual(new byte[] { 67, 66 }))
            throw new StorageCorruptionException("The content health probe failed.");
    }
}
