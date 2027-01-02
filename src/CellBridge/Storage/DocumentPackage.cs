using System.Text.Json.Serialization;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;

namespace CellBridge.Storage.Abstractions;

/// <summary>Version-bound canonical graph root used to reproduce the exact package bytes.</summary>
public sealed record DocumentPackageRoot(IndexedGraphScope Scope, ExtendedId StorageIndex,
    IndexedCellId Cell, ExtendedId Revision, ExtendedId RootObject);

/// <summary>
/// A package is a derived representation, never a physical content-store key.
/// <see cref="PackageDigest"/> is the deterministic Merkle chunk-tree digest over the
/// ordered FSSHTTPD leaf chunks; <see cref="ContentSha256"/> is an optional flat whole-file
/// SHA-256 recorded when whole-file bytes are already in hand.
/// </summary>
public sealed record DocumentPackage(Guid ResourceId, long LifecycleGeneration,
    ulong RevisionNumber, int ReconstructionVersion, DocumentPackageRoot Root, long Length, string PackageDigest)
{
    public const int CurrentReconstructionVersion = 2;

    /// <summary>Optional flat whole-file SHA-256 recorded when whole-file bytes were already in hand; null on delta saves.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? ContentSha256 { get; init; }

    /// <summary>SHA-256 of the canonical ZIP index, bound to this immutable revision.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? ZipIndexSha256 { get; init; }

    /// <summary>Optional SHA-256 binding compressed OCS identifiers to the canonical ZIP index.</summary>
    [JsonInclude, JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    internal string? ZipCollaborationIdsSha256 { get; init; }

    [JsonInclude, JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    internal bool? OcsPresentationSupported { get; init; }

    [JsonInclude, JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    internal string? ZipPresentationAliasesSha256 { get; init; }

    /// <summary>The host accepted these original bytes as opaque content, independent of later renames.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool IsOpaqueHostContent { get; init; }

    /// <summary>Canonical extension of a validated host file.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? HostFileExtension { get; init; }

    /// <summary>The stored bytes encode a complete online OneNote graph, not a standalone revision store.</summary>
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool IsOneNoteOnline { get; init; }

    internal bool HasValidDigests() =>
        IsValidSha256(PackageDigest) && (ContentSha256 is null || IsValidSha256(ContentSha256)) &&
        (ZipIndexSha256 is null || IsValidSha256(ZipIndexSha256)) &&
        (ZipCollaborationIdsSha256 is null || ZipIndexSha256 is not null && IsValidSha256(ZipCollaborationIdsSha256)) &&
        (OcsPresentationSupported is null || ZipIndexSha256 is not null) &&
        (ZipPresentationAliasesSha256 is null || OcsPresentationSupported == true && ZipIndexSha256 is not null &&
            IsValidSha256(ZipPresentationAliasesSha256)) &&
        (OcsPresentationSupported != true || ZipPresentationAliasesSha256 is not null) &&
        (!IsOpaqueHostContent || ContentSha256 is not null && ZipIndexSha256 is null && HostFileExtension is null) &&
        (!IsOneNoteOnline || HostFileExtension is ".one" or ".onetoc2") &&
        (HostFileExtension is null || HostFileValidation.IsSupported(HostFileExtension) &&
            (IsOneNoteOnline || ContentSha256 is not null) && ZipIndexSha256 is null);

    internal void ValidateDescriptor(long maxDocumentBytes)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxDocumentBytes);
        if (ReconstructionVersion != CurrentReconstructionVersion ||
            ResourceId != Root.Scope.ResourceId || LifecycleGeneration != Root.Scope.LifecycleGeneration ||
            Root.Scope.TargetPartition != 0 || RevisionNumber == 0 || Length < 0 || !HasValidDigests())
            throw new StorageCorruptionException("Invalid or unsupported package reconstruction descriptor.");
        StorageLimits.Check("document bytes", Length, maxDocumentBytes);
    }

    internal void ValidateStoredDescriptor(long maxDocumentBytes, long fileSequence)
    {
        ValidateDescriptor(maxDocumentBytes);
        // Metadata-only revisions can still point at the first file publication.
        if (IsOpaqueHostContent ? fileSequence != 1 : ZipIndexSha256 is null && HostFileExtension is null)
            throw new StorageCorruptionException("The file revision is missing its validation metadata.");
    }

    public static bool IsValidSha256(string? value) =>
        value is { Length: 64 } && value.All(static c => c is >= '0' and <= '9' or >= 'a' and <= 'f');
}

public interface IDocumentPackageReader
{
    /// <summary>Returns a lazy verified seekable stream for this immutable version. Authorization belongs to the caller.</summary>
    ValueTask<Stream> OpenReadAsync(DocumentPackage package, CancellationToken cancellationToken = default);
}

/// <summary>
/// Produces a verified lazy seekable <see cref="ChunkMapStream"/> over the package's
/// FSSHTTPD chunk map (fetching and SHA-256-verifying only the chunks actually read).
/// </summary>
public sealed class GraphDocumentPackageReader(
    Func<DocumentPackage, CancellationToken, ValueTask<FileChunkMap>> loadMap,
    IContentStore content, long maxDocumentBytes, long maxObjectBytes,
    Func<DocumentPackage, CancellationToken, ValueTask<ValidatedZipIndex?>>? loadIndex = null) : IDocumentPackageReader
{
    internal Func<DocumentPackage, CancellationToken, ValueTask<bool>>? WasPruned { get; init; }
    internal long? MaxSelectedElementBytes { get; init; }

    public async ValueTask<Stream> OpenReadAsync(DocumentPackage package, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        package.ValidateDescriptor(maxDocumentBytes);
        var map = await loadMap(package, cancellationToken);
        if (map.TotalLength != package.Length || map.PackageDigest != package.PackageDigest)
            throw new StorageCorruptionException("Derived package disagrees with its recorded length or digest.");

        // A pruned index can require reading payloads to rebuild it.
        if (map.PhysicalBytes > MaxSelectedElementBytes)
            throw new InvalidDataException("The selected package's physical elements exceed the graph byte limit.");

        ValidatedZipIndex? index = null;
        if (loadIndex is not null && package.ZipIndexSha256 is not null)
        {
            index = await loadIndex(package, cancellationToken);
            if (index is null)
            {
                // A concurrent save may have pruned the selected revision and its last index.
                // Rebuild only from the selected immutable graph, then check the recorded digest.
                if (WasPruned is null || !await WasPruned(package, cancellationToken))
                    throw new StorageCorruptionException("The selected revision is missing its ZIP validation index.");
                await using var source = new ChunkMapStream(map, content, maxObjectBytes);
                try
                {
                    index = (await OfficePackageValidation.ValidateRecoveryPackageAsync(source, maxDocumentBytes, cancellationToken))
                        .ForRecordedDigest(package.ZipIndexSha256);
                }
                catch (InvalidDataException error)
                {
                    throw new StorageCorruptionException("The selected Office package failed ZIP validation.", error);
                }
            }
            index.ValidateFor(package, maxDocumentBytes);
        }
        return new ChunkMapStream(map, content, maxObjectBytes)
        {
            Package = package, ZipIndex = index,
            MaxRetainedCacheBytes = MaxSelectedElementBytes.HasValue ? ChunkMapStream.GetSelectedCacheUpperBound(map) : 0,
        };
    }
}
