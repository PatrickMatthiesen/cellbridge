using System.Collections.Immutable;
using System.Security.Cryptography;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB;

namespace CellBridge.Storage.Abstractions;

/// <summary>Offline graph access for a complete normalized recovery snapshot. Ordinary requests use repository indexes.</summary>
public sealed class NormalizedSnapshotGraphSource : IIndexedGraphSource
{
    private readonly NormalizedDocumentSnapshot snapshot;
    private readonly IContentStore content;
    private readonly StorageLimits limits;
    private readonly IndexedCheckpointPolicy checkpointPolicy;
    private readonly IndexedGraphScope fileScope;
    private readonly Dictionary<ExtendedId, ImmutableArray<IndexedObjectDefinition>> fileGroups;
    private readonly Dictionary<ExtendedId, ContentHandle> fileHandles;
    private readonly Dictionary<ExtendedId, IndexedBlobMetadata> fileBlobs;
    private readonly Dictionary<string, ValidatedZipIndex> packageIndexes;
    private readonly Dictionary<(IndexedGraphScope, ExtendedId), GraphElementState> elements;
    private readonly Dictionary<(IndexedGraphScope, ExtendedId), IndexedRevisionManifest> revisions;
    private readonly Dictionary<(IndexedGraphScope, ExtendedId), ImmutableArray<IndexedObjectDefinition>> groups;
    private readonly Dictionary<(IndexedGraphScope, ExtendedId), NormalizedMappingRoot> roots;
    private readonly Dictionary<(IndexedGraphScope, IndexedMappingKey), NormalizedMappingInterval[]> intervals;

    public NormalizedSnapshotGraphSource(NormalizedDocumentSnapshot snapshot, IContentStore content, StorageLimits limits,
        IndexedCheckpointPolicy? checkpointPolicy = null)
    {
        this.snapshot = snapshot; this.content = content; this.limits = limits;
        this.checkpointPolicy = checkpointPolicy ?? IndexedCheckpointPolicy.Default;
        elements = snapshot.Elements.ToDictionary(value => (value.Scope, value.Element.Id), value => value.Element);
        revisions = snapshot.GraphRevisions.ToDictionary(value => (value.Scope, value.ElementId));
        groups = snapshot.Objects.GroupBy(value => (value.Scope, value.GroupElement))
            .ToDictionary(group => group.Key, group => group.OrderBy(value => value.Ordinal).ToImmutableArray());
        // All retained revisions in a document use the same file scope. Build
        // these lookups once, even when the archive has many historical roots.
        fileScope = new(snapshot.Current.Head.ResourceId, snapshot.Current.Head.LifecycleGeneration, 0);
        fileGroups = groups.Where(pair => pair.Key.Item1 == fileScope).ToDictionary(pair => pair.Key.Item2, pair => pair.Value);
        fileHandles = elements.Where(pair => pair.Key.Item1 == fileScope).ToDictionary(pair => pair.Key.Item2, pair => pair.Value.Payload);
        fileBlobs = snapshot.Blobs.Where(b => b.Scope == fileScope).ToDictionary(b => b.ElementId);
        packageIndexes = snapshot.PackageIndexes.ToDictionary(index => index.PackageDigest, StringComparer.Ordinal);
        roots = snapshot.MappingRoots.ToDictionary(value => (value.Scope, value.Id));
        intervals = snapshot.MappingIntervals.GroupBy(value => (value.Mapping.Scope, value.Mapping.Key))
            .ToDictionary(group => group.Key, group => group.OrderBy(value => value.StartSequence).ToArray());
    }

    public ImmutableArray<IndexedStorageMapping> Mappings(IndexedGraphScope scope, ExtendedId index)
    {
        var root = Root(scope, index);
        return intervals.Where(pair => pair.Key.Item1 == scope).Select(pair => Selected(pair.Value, root.Sequence))
            .Where(value => value is not null).Select(value => value!.Mapping with { StorageIndex = index }).ToImmutableArray();
    }

    public ImmutableArray<IndexedObjectBinding> Bindings(IndexedGraphScope scope, long sequence)
    {
        var checkpoint = snapshot.Checkpoints.Where(value => value.Scope == scope && value.Sequence <= sequence)
            .OrderByDescending(value => value.Sequence).FirstOrDefault()
            ?? throw new StorageCorruptionException("The selected recovery graph has no checkpoint.");
        return IndexedDocumentGraph.Replay(checkpoint, snapshot.BindingDeltas.Where(value => value.Scope == scope &&
            value.Sequence > checkpoint.Sequence && value.Sequence <= sequence).OrderBy(value => value.Sequence), sequence, checkpointPolicy);
    }

    public IDocumentPackageReader PackageReader() => new GraphDocumentPackageReader((package, ct) =>
    {
        ct.ThrowIfCancellationRequested();
        var revision = snapshot.ApplicationRevisions.SingleOrDefault(value => value.RevisionNumber == package.RevisionNumber);
        if (revision?.Package != package || revision.Partitions.SingleOrDefault(value => value.Kind == 0)?.StorageIndex != package.Root.StorageIndex)
            throw new StorageCorruptionException("The package does not match its immutable recovery revision.");
        return ValueTask.FromResult(ChunkMap(package, ct));
    }, content, limits.MaxDocumentBytes, limits.MaxObjectBytes, (package, _) =>
        ValueTask.FromResult(packageIndexes.GetValueOrDefault(package.PackageDigest)));

    private FileChunkMap ChunkMap(DocumentPackage package, CancellationToken ct)
    {
        if (package.Root.Scope != fileScope)
            throw new StorageCorruptionException("Recovered package belongs to another file scope.");
        var bindings = Bindings(fileScope, Root(fileScope, package.Root.StorageIndex).Sequence);
        return IndexedDocumentGraph.BuildFileChunkMap(package.Root, bindings, fileGroups, fileHandles, fileBlobs,
            limits.MaxDocumentBytes, ct);
    }

    /// <summary>Re-derive package and ZIP metadata from verified graph elements during offline import.</summary>
    public async ValueTask VerifyPackagesAsync(CancellationToken ct = default, int? portableEntryLimit = null)
    {
        static bool IsOffice(string name) => Path.GetExtension(name).ToLowerInvariant() is ".docx" or ".xlsx" or ".pptx";
        var path = snapshot.Current.Head.Path;
        var office = IsOffice(path);
        if (portableEntryLimit.HasValue && !office)
            throw new NotSupportedException("Portable file recovery supports DOCX, XLSX and PPTX packages.");
        var hadOpaqueName = snapshot.PathClaims.Any(name => !IsOffice(name));
        var verified = new HashSet<(string Digest, string? FlatDigest, string? IndexDigest)>();
        foreach (var package in snapshot.ApplicationRevisions.Select(r => r.Package).Append(snapshot.Current.Head.Package)
                     .Concat(snapshot.Deliveries.Select(d => d.Package)).Distinct())
        {
            ct.ThrowIfCancellationRequested();
            var map = ChunkMap(package, ct);
            if (map.PackageDigest != package.PackageDigest || map.TotalLength != package.Length)
                throw new StorageCorruptionException("Recovered graph disagrees with its package.");
            if (!verified.Add((package.PackageDigest, package.ContentSha256, package.ZipIndexSha256))) continue;
            var validationPath = path;
            if (package.ZipIndexSha256 is not null)
            {
                if (!packageIndexes.TryGetValue(package.PackageDigest, out var index))
                    throw new StorageCorruptionException("Missing ZIP validation index during recovery.");
                index.ValidateFor(package, limits.MaxDocumentBytes);
                // A rename changes only the current path. Internal recovery must
                // still verify every historical package in its original format.
                // Portable archives additionally enforce the selected path.
                if (!portableEntryLimit.HasValue)
                    validationPath = index.Entries.Any(e => e.FullName == "word/document.xml") ? "revision.docx"
                        : index.Entries.Any(e => e.FullName == "ppt/presentation.xml") ? "revision.pptx"
                        : "revision.xlsx"; // Includes workbooks with a relocated main part.
            }
            await using var stream = new ChunkMapStream(map, content, limits.MaxObjectBytes);
            if (package.ContentSha256 is { } flat &&
                Convert.ToHexStringLower(await SHA256.HashDataAsync(stream, ct)) != flat)
                throw new StorageCorruptionException("Recovered package SHA-256 disagrees with its bytes.");
            if (package.ZipIndexSha256 is null && !portableEntryLimit.HasValue)
            {
                if (!office || stream.Length < 2) continue;
                stream.Position = 0;
                var prefix = new byte[2];
                await stream.ReadExactlyAsync(prefix, ct);
                if (!prefix.AsSpan().SequenceEqual("PK"u8))
                {
                    var tail = new byte[Math.Min(stream.Length, ushort.MaxValue + 22)];
                    stream.Position = stream.Length - tail.Length;
                    await stream.ReadExactlyAsync(tail, ct);
                    if (OfficePackageValidation.FindEnd(tail) < 0) continue;
                }
            }
            try
            {
                var computed = await OfficePackageValidation.ValidateChunkedDocumentAsync(stream, validationPath,
                    limits.MaxDocumentBytes, parentIndex: null, ct);
                if (portableEntryLimit is { } limit) StorageLimits.Check("recovery entries", computed.Entries.Length, limit);
                // A rename can give an opaque host upload an Office extension. Such
                // revisions have a verified flat hash but no reusable ZIP evidence.
                // Still validate the full ZIP above. Portable packages require the index.
                if (package.ZipIndexSha256 is { } checksum
                    ? computed.ComputeDigest() != checksum
                    : portableEntryLimit.HasValue || package.ContentSha256 is null || !hadOpaqueName)
                    throw new StorageCorruptionException("Recovered ZIP validation index disagrees with its bytes.");
            }
            catch (InvalidDataException error)
            {
                throw new StorageCorruptionException("Recovered Office package failed ZIP validation.", error);
            }
        }
    }

    public async ValueTask<DataElement> ReadElementAsync(IndexedGraphScope scope, ExtendedId id, CancellationToken cancellationToken = default)
    {
        if (!elements.TryGetValue((scope, id), out var value)) throw new StorageCorruptionException("Missing immutable recovery element.");
        return new((DataElementType)value.Type, IndexedDocumentGraph.Restore(id), new(value.Serial.Guid, value.Serial.Value))
            { Data = await content.ReadVerifiedAsync(value.Payload, limits.MaxObjectBytes, cancellationToken) };
    }

    public ValueTask<IndexedStorageMapping?> FindMappingAsync(IndexedGraphScope scope, ExtendedId storageIndex,
        IndexedMappingKey key, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var root = Root(scope, storageIndex);
        var selected = intervals.TryGetValue((scope, key), out var values) ? Selected(values, root.Sequence) : null;
        return ValueTask.FromResult<IndexedStorageMapping?>(selected is null ? null : selected.Mapping with { StorageIndex = storageIndex });
    }

    public ValueTask<IndexedRevisionManifest?> ReadRevisionAsync(IndexedGraphScope scope, ExtendedId manifest,
        CancellationToken cancellationToken = default)
    { cancellationToken.ThrowIfCancellationRequested(); return ValueTask.FromResult(revisions.GetValueOrDefault((scope, manifest))); }

    public ValueTask<ImmutableArray<IndexedObjectDefinition>> ReadGroupAsync(IndexedGraphScope scope, ExtendedId group,
        CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        return ValueTask.FromResult(elements.TryGetValue((scope, group), out var element) &&
            element.Type == (uint)DataElementType.ObjectGroupDataElementData ? groups.GetValueOrDefault((scope, group), []) : default);
    }

    private NormalizedMappingRoot Root(IndexedGraphScope scope, ExtendedId index) => roots.GetValueOrDefault((scope, index))
        ?? throw new StorageCorruptionException("Missing logical recovery mapping root.");

    private static NormalizedMappingInterval? Selected(NormalizedMappingInterval[] values, long sequence)
    {
        int low = 0, high = values.Length;
        while (low < high)
        {
            var middle = low + (high - low) / 2;
            if (values[middle].StartSequence <= sequence) low = middle + 1; else high = middle;
        }
        return low > 0 && (values[low - 1].EndSequence is not { } end || sequence < end) ? values[low - 1] : null;
    }
}
