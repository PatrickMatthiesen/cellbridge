using System.Collections.Immutable;
using System.Security.Cryptography;
using CellBridge.FssHttpB;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>Creates canonical Office graph records without storing a second whole-file projection.</summary>
public static class IndexedDocumentPublicationBuilder
{
    public static ValueTask<PreparedDocumentCreate> CreateAsync(Guid resourceId, string path, byte[] bytes,
        DocumentSecurity security, IContentStore content, StorageLimits limits, CancellationToken cancellationToken = default,
        long lifecycleGeneration = 1) =>
        CreateAsync(resourceId, path, bytes, security, content, limits, cancellationToken, false, lifecycleGeneration);

    internal static async ValueTask<PreparedDocumentCreate> CreateAsync(Guid resourceId, string path, byte[] bytes,
        DocumentSecurity security, IContentStore content, StorageLimits limits, CancellationToken cancellationToken,
        bool collectCollaborationIds, long lifecycleGeneration = 1)
    {
        if (resourceId == Guid.Empty) throw new ArgumentException("A nonempty resource identity is required.", nameof(resourceId));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(lifecycleGeneration);
        var document = new StoredDocument(path);
        var input = await PrepareInputAsync(bytes, document.Url, limits, cancellationToken, collectCollaborationIds);
        // Initialize the version and metadata. The file bytes live in the graph below.
        document.SetContent([]);
        var filePartition = document.FilePartition;
        var built = FileContentPartitionBuilder.BuildChunkedQueryChangesResponse(
            1, input.Bytes, filePartition.FssHttpBIdentity, filePartition.KnowledgeSequence,
            validatedBoundaries: input.Validation?.ChunkBoundaries ?? input.OneNoteBoundaries);
        var queryData = (QueryChangesSubResponseData)built.SubResponses[0].Data!;
        var knowledge = filePartition.KnowledgeSequence;
        var elements = built.DataElementPackage!.DataElements;
        foreach (var element in elements)
            element.SerialNumber = new SerialNumber(filePartition.ProtocolIdentity.SerialGuid, checked(++knowledge));
        var graph = PartitionGraphSnapshot.FromOwnedElements(elements.ToDictionary(element => element.DataElementExtendedGuid),
            queryData.StorageIndexExtendedGuid);
        return await CreateFromOwnedGraphAsync(resourceId, lifecycleGeneration, document, input, graph,
            elements, knowledge, security, content, limits, cancellationToken);
    }

    internal static async ValueTask<PreparedDocumentCreate> CreateFromGraphAsync(Guid resourceId, long lifecycleGeneration,
        StoredDocument document, byte[] bytes, PartitionGraphSnapshot graph, ulong knowledge,
        DocumentSecurity security, IContentStore content, StorageLimits limits, CancellationToken cancellationToken = default)
    {
        var input = await PrepareInputAsync(bytes, document.Url, limits, cancellationToken);
        return await CreateFromOwnedGraphAsync(resourceId, lifecycleGeneration, document, input, graph,
            graph.Elements, knowledge, security, content, limits, cancellationToken);
    }

    private readonly record struct PreparedInput(byte[] Bytes, OfficePackageValidation.ValidatedDocumentResult? Validation,
        string? HostExtension, bool IsOneNoteOnline, int[]? OneNoteBoundaries = null);

    private static async ValueTask<PreparedInput> PrepareInputAsync(
        byte[] bytes, string path, StorageLimits limits, CancellationToken cancellationToken,
        bool collectCollaborationIds = false)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        StorageLimits.Check("document bytes", bytes.LongLength, limits.MaxDocumentBytes);
        cancellationToken.ThrowIfCancellationRequested();
        bytes = bytes.ToArray();
        var hostExtension = HostFileValidation.ExtensionForPath(path);
        bool online = hostExtension is ".one" or ".onetoc2" && OneNoteOnlinePackage.Matches(bytes);
        OfficePackageValidation.ValidatedDocumentResult? validation = null;
        int[]? oneNoteBoundaries = null;
        if (hostExtension is not null)
        {
            using var input = new MemoryStream(bytes, writable: false);
            if (online)
                (_, oneNoteBoundaries) = await OneNoteOnlinePackage.ReadWithBoundariesAsync(input, hostExtension, limits, cancellationToken);
            else
                await HostFileValidation.ValidateAsync(input, hostExtension, limits.MaxDocumentBytes, cancellationToken);
        }
        else if (HostFileValidation.HasOneNoteSignature(bytes))
            throw new InvalidDataException("A standalone OneNote file requires the matching extension.");
        // Creation also supports opaque host content. Detect ZIPs with a prefix
        // by their end record so they receive the same checks as ordinary ZIPs.
        else if (OfficeDocumentFormat.ForPath(path) is { } format &&
            (format.MacroEnabled || bytes.AsSpan().StartsWith("PK"u8) || OfficePackageValidation.FindEnd(bytes) >= 0))
        {
            using var input = new MemoryStream(bytes, writable: false);
            validation = await OfficePackageValidation.ValidateWholeFileAsync(input, path, limits.MaxDocumentBytes,
                cancellationToken, collectCollaborationIds);
        }
        return new(bytes, validation, hostExtension, online, oneNoteBoundaries);
    }

    private static async ValueTask<PreparedDocumentCreate> CreateFromOwnedGraphAsync(Guid resourceId, long lifecycleGeneration,
        StoredDocument document, PreparedInput input, PartitionGraphSnapshot graph,
        IReadOnlyCollection<DataElement> elements, ulong knowledge, DocumentSecurity security, IContentStore content,
        StorageLimits limits, CancellationToken cancellationToken)
    {
        var (bytes, validation, hostExtension, online, _) = input;
        var indexSerial = elements.Single(element => element.DataElementType == DataElementType.StorageIndexDataElementData).SerialNumber;
        StorageLimits.Check("graph elements", elements.Count, limits.MaxGraphElements);
        StorageLimits.Check("graph bytes", elements.Sum(element => (long)element.Data!.Length), limits.MaxGraphBytes);
        var scope = new IndexedGraphScope(resourceId, lifecycleGeneration, 0);
        var records = new List<IndexedElementMetadata>(elements.Count);
        foreach (var element in elements)
        {
            cancellationToken.ThrowIfCancellationRequested();
            records.Add(IndexedDocumentGraph.ReadMetadata(scope, element));
        }
        var nonIndexElements = elements.Where(element => element.DataElementType != DataElementType.StorageIndexDataElementData).ToArray();
        foreach (var element in nonIndexElements)
            StorageLimits.Check("graph object bytes", element.Data!.LongLength, limits.MaxObjectBytes);
        var payloads = new PreparedContent[nonIndexElements.Length];
        for (int i = 0; i < payloads.Length; i++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            payloads[i] = new(nonIndexElements[i].Data!);
        }
        var writtenHandles = await content.WritePreparedCreateAsync(payloads, cancellationToken);
        var descriptors = ImmutableArray.CreateBuilder<GraphElementState>(nonIndexElements.Length);
        var handlesById = new Dictionary<ExtendedId, ContentHandle>(nonIndexElements.Length);
        var payloadsByHandle = new Dictionary<ContentHandle, byte[]>(nonIndexElements.Length);
        for (int i = 0; i < nonIndexElements.Length; i++)
        {
            var element = nonIndexElements[i];
            var id = IndexedDocumentGraph.Capture(element.DataElementExtendedGuid);
            var handle = writtenHandles[i];
            handlesById[id] = handle;
            payloadsByHandle.TryAdd(handle, payloads[i].Bytes);
            descriptors.Add(new(id, (uint)element.DataElementType,
                new(element.SerialNumber.Guid, element.SerialNumber.Value), handle) { MappingSerials = [] });
        }
        var index = IndexedDocumentGraph.Capture(graph.StorageIndex);
        var cell = IndexedDocumentGraph.Capture(graph.FileCell);
        var revision = IndexedDocumentGraph.Capture(graph.Revision!);
        var resolved = await IndexedDocumentGraph.ResolveFileCellAsync(scope, index, cell, revision,
            new IndexedGraphOverlaySource(scope, records), limits.GraphTraversalLimits(), cancellationToken);
        var root = new DocumentPackageRoot(scope, index, cell, revision, IndexedDocumentGraph.Capture(graph.RootObject!));
        var groupsById = records.Where(r => r.ObjectGroupElement is not null)
            .ToDictionary(r => r.ObjectGroupElement!, r => r.Objects);
        var blobsById = records.Where(r => r.BlobMetadata is not null)
            .ToDictionary(r => r.BlobMetadata!.ElementId, r => r.BlobMetadata!);
        var chunkMap = IndexedDocumentGraph.BuildFileChunkMap(root, resolved.Bindings, groupsById, handlesById, blobsById,
            limits.MaxDocumentBytes, cancellationToken);
        if (chunkMap.TotalLength != bytes.LongLength)
            throw new StorageCorruptionException("The initial graph disagrees with the submitted file length.");
        // The recorded graph and the file used for ZIP validation must describe
        // exactly the same bytes, including when a caller supplies a captured graph.
        foreach (var slice in chunkMap.Slices)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var source = bytes.AsSpan(checked((int)slice.StartOffset), slice.Length);
            if (!source.SequenceEqual(payloadsByHandle[slice.ElementHandle].AsSpan(slice.OffsetInElement, slice.Length)))
                throw new StorageCorruptionException("The initial graph disagrees with the submitted file bytes.");
        }
        var zipIndex = validation?.ToIndex(chunkMap);
        var zipIndexDigest = zipIndex?.ComputeDigest();
        var flatSha256 = chunkMap.Slices.Length == 1 ? chunkMap.Slices[0].DataSha256 :
            Convert.ToHexStringLower(SHA256.HashData(bytes));
        var package = new DocumentPackage(resourceId, lifecycleGeneration, 1, DocumentPackage.CurrentReconstructionVersion, root,
            bytes.LongLength, chunkMap.PackageDigest)
        {
            ContentSha256 = flatSha256,
            ZipIndexSha256 = zipIndexDigest,
            ZipCollaborationIdsSha256 = validation?.CollectsCollaborationIds == true
                ? zipIndex!.ComputeCollaborationIdsDigest(zipIndexDigest!) : null,
            OcsPresentationSupported = validation?.OcsPresentationSupported,
            ZipPresentationAliasesSha256 = zipIndex?.ComputePresentationAliasesDigest(zipIndexDigest!),
            IsOpaqueHostContent = zipIndex is null && hostExtension is null,
            HostFileExtension = hostExtension,
            IsOneNoteOnline = online,
        };
        var partitions = ImmutableArray.CreateBuilder<PreparedPartitionPublication>();
        var storedElements = descriptors.ToImmutable();
        foreach (var partition in new[] { document.FilePartition, document.MetadataPartition, document.EditorsTablePartition })
        {
            var partScope = scope with { TargetPartition = (int)partition.Kind };
            var file = partition.Kind == DocumentPartitionKind.FileContents;
            var head = new PartitionHead((int)partition.Kind, partition.ProtocolIdentity.Capture(),
                file ? knowledge : partition.KnowledgeSequence,
                file ? index : null, 1, file ? [] : partition.Content.ToImmutableArray())
            { StorageIndexSerial = file ? new(indexSerial.Guid, indexSerial.Value) : null,
                ElementCount = file ? storedElements.Length : 0, ElementBytes = file ? storedElements.Sum(element => element.Payload.Length) : 0 };
            var bindings = file ? resolved.Bindings : [];
            partitions.Add(new(head with { StorageIndex = null, Knowledge = 0, PublicationSequence = 0, ElementCount = 0, ElementBytes = 0, InlineContent = [] },
                head, file ? storedElements : [], [], file ? records.SelectMany(record => record.Mappings).ToImmutableArray() : [],
                file ? records.Where(record => record.Revision is not null).Select(record => record.Revision!).ToImmutableArray() : [],
                file ? records.SelectMany(record => record.Objects).ToImmutableArray() : [],
                IndexedDocumentGraph.Difference(partScope, 0, 1, [], bindings))
            {
                Checkpoint = IndexedDocumentGraph.Checkpoint(partScope, 1, bindings),
                Cells = file ? records.Where(record => record.CellManifest is not null).Select(record => record.CellManifest!).ToImmutableArray() : [],
                StorageManifests = file ? records.Where(record => record.StorageManifest is not null).Select(record => record.StorageManifest!).ToImmutableArray() : [],
                Blobs = file ? records.Where(record => record.BlobMetadata is not null).Select(record => record.BlobMetadata!).ToImmutableArray() : [],
                MappingChanges = file ? records.SelectMany(record => record.Mappings).Select(mapping => new IndexedMappingChange(mapping.Key, new(mapping.Target, mapping.Serial))).ToImmutableArray() : [],
            });
        }
        var prepared = partitions.ToImmutable();
        var author = security.ModifiedBy ?? security.CreatedBy ?? new("unknown", "unknown", "unknown");
        var application = new DocumentRevisionRecord(resourceId, lifecycleGeneration, 1, document.ContentVersion, document.LastModifiedUtc,
            author, package, prepared.Where(partition => partition.After.Kind != 2).Select(partition => partition.After).ToImmutableArray());
        var headRecord = new DocumentHead(resourceId, document.Url, StorageIds.PathKey(document.Url), document.CreatedUtc,
            document.LastModifiedUtc, document.ContentVersion, 0, lifecycleGeneration, false, package, security, 1, new()
            {
                GraphElements = storedElements.Length, GraphBytes = storedElements.Sum(element => element.Payload.Length), Revisions = 1,
                StoredBytes = storedElements.Select(element => element.Payload).DistinctBy(handle => handle.Key).Sum(handle => handle.Length),
            });
        return new(headRecord, CoordinationState.Empty, [], prepared, application) { ZipIndex = zipIndex };
    }
}
