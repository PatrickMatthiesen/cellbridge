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
        bytes = CopyInput(bytes, limits, cancellationToken);
        using var source = new MemoryStream(bytes, writable: false);
        var input = await ValidateInputAsync(source, bytes, bytes, document.Url, limits, cancellationToken, collectCollaborationIds);
        // Initialize the version and metadata. The file bytes live in the graph below.
        document.SetContent([]);
        var filePartition = document.FilePartition;
        var built = FileContentPartitionBuilder.BuildChunkedQueryChangesResponse(
            1, bytes, filePartition.FssHttpBIdentity, filePartition.KnowledgeSequence,
            validatedBoundaries: input.Validation?.ChunkBoundaries ?? input.OneNoteBoundaries);
        var queryData = (QueryChangesSubResponseData)built.SubResponses[0].Data!;
        var knowledge = filePartition.KnowledgeSequence;
        var elements = built.DataElementPackage!.DataElements;
        foreach (var element in elements)
            element.SerialNumber = new SerialNumber(filePartition.ProtocolIdentity.SerialGuid, checked(++knowledge));
        var graph = PartitionGraphSnapshot.FromOwnedElements(elements.ToDictionary(element => element.DataElementExtendedGuid),
            queryData.StorageIndexExtendedGuid);
        return await CreateFromOwnedGraphAsync(document, input, CaptureRoot(resourceId, lifecycleGeneration, graph), bytes,
            elements, knowledge, security, content, limits, cancellationToken);
    }

    internal static async ValueTask<PreparedDocumentCreate> CreateFromGraphAsync(Guid resourceId, long lifecycleGeneration,
        StoredDocument document, byte[] bytes, PartitionGraphSnapshot graph, ulong knowledge,
        DocumentSecurity security, IContentStore content, StorageLimits limits, CancellationToken cancellationToken = default)
    {
        bytes = CopyInput(bytes, limits, cancellationToken);
        using var source = new MemoryStream(bytes, writable: false);
        var input = await ValidateInputAsync(source, bytes, bytes, document.Url, limits, cancellationToken,
            collectCollaborationIds: false);
        return await CreateFromOwnedGraphAsync(document, input, CaptureRoot(resourceId, lifecycleGeneration, graph), bytes,
            graph.Elements, knowledge, security, content, limits, cancellationToken);
    }

    internal static async ValueTask<PreparedDocumentCreate> CreateFromStreamAsync(Guid resourceId, string path,
        Stream source, DocumentSecurity security, IContentStore content, StorageLimits limits,
        CancellationToken ct, bool collectCollaborationIds)
    {
        ct.ThrowIfCancellationRequested();
        var limit = CellBridgeDocumentService.WholeFileLimit(path, limits);
        long? expected = source.CanSeek ? checked(source.Length - source.Position) : null;
        if (expected is { } length) StorageLimits.Check("document bytes", length, limit);

        // Pin a private copy for validation, chunking and final verification. The
        // caller's file may change while the import is writing immutable groups.
        await using var staged = CellBridgeDocumentService.OpenSaveStagingStream();
        var (actual, sha256) = await DocumentStagingContent.CopyAndHashAsync(source, staged, "document bytes",
            limit, ct);
        if (expected is not null && actual != expected)
            throw new IOException("The document length changed while being imported.");

        return await CreateFromSnapshotAsync(resourceId, path, staged, sha256, security, content, limits, ct, collectCollaborationIds);
    }

    internal static async ValueTask<PreparedDocumentCreate> CreateFromSnapshotAsync(Guid resourceId, string path,
        FileStream staged, string sha256, DocumentSecurity security, IContentStore content, StorageLimits limits,
        CancellationToken ct, bool collectCollaborationIds)
    {
        long actual = staged.Length;
        var document = new StoredDocument(path);
        var header = new byte[(int)Math.Min(actual, 64)];
        staged.Position = 0;
        await staged.ReadExactlyAsync(header, ct);
        // An Office package can start with a non-ZIP prefix. Only its end record
        // and comment are needed to detect it before running full validation.
        var tail = new byte[(int)Math.Min(actual, 22 + ushort.MaxValue)];
        staged.Position = actual - tail.Length;
        await staged.ReadExactlyAsync(tail, ct);
        var input = await ValidateInputAsync(staged, header, tail, document.Url, limits, ct, collectCollaborationIds);

        document.SetContent([]);
        var partition = document.FilePartition;
        var identity = partition.FssHttpBIdentity;
        var scope = new IndexedGraphScope(resourceId, 1, 0);
        var groups = new StreamedFileGroups(scope, content, limits, staged, creating: true);
        var knowledge = partition.KnowledgeSequence;
        ValueTask Emit(DataElement element, CancellationToken token)
        {
            element.SerialNumber = new SerialNumber(partition.ProtocolIdentity.SerialGuid, checked(++knowledge));
            return groups.AddAsync(element, token);
        }

        var response = await FileContentPartitionBuilder.BuildChunkedQueryChangesResponseAsync(
            1, staged, identity, partition.KnowledgeSequence, input.Validation?.ChunkBoundaries ?? input.OneNoteBoundaries ?? [],
            ct, Emit);
        await groups.FlushAsync(ct);
        var elements = response.DataElementPackage!.DataElements;
        foreach (var element in elements)
            element.SerialNumber = new SerialNumber(partition.ProtocolIdentity.SerialGuid, checked(++knowledge));
        var index = ((QueryChangesSubResponseData)response.SubResponses[0].Data!).StorageIndexExtendedGuid;
        var root = new DocumentPackageRoot(scope, IndexedDocumentGraph.Capture(index), IndexedDocumentGraph.Capture(identity.CellId),
            IndexedDocumentGraph.Capture(identity.RevisionId), IndexedDocumentGraph.Capture(identity.ObjectGuid));
        return await CreateFromOwnedGraphAsync(document, input, root, default, elements, knowledge, security, content,
            limits, ct, new StreamedImport(sha256, groups));
    }

    private sealed record StreamedImport(string Sha256, StreamedFileGroups Groups);

    private static DocumentPackageRoot CaptureRoot(Guid id, long generation, PartitionGraphSnapshot graph) =>
        new(new(id, generation, 0), IndexedDocumentGraph.Capture(graph.StorageIndex), IndexedDocumentGraph.Capture(graph.FileCell),
            IndexedDocumentGraph.Capture(graph.Revision!), IndexedDocumentGraph.Capture(graph.RootObject!));

    private static byte[] CopyInput(byte[] bytes, StorageLimits limits, CancellationToken ct)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        StorageLimits.Check("document bytes", bytes.LongLength, limits.MaxDocumentBytes);
        ct.ThrowIfCancellationRequested();
        return bytes.ToArray();
    }

    private readonly record struct PreparedInput(OfficePackageValidation.ValidatedDocumentResult? Validation,
        string? HostExtension, bool IsOneNoteOnline, int[]? OneNoteBoundaries);

    private static async ValueTask<PreparedInput> ValidateInputAsync(Stream input, ReadOnlyMemory<byte> header,
        ReadOnlyMemory<byte> tail, string path, StorageLimits limits, CancellationToken cancellationToken,
        bool collectCollaborationIds)
    {
        input.Position = 0;
        var hostExtension = HostFileValidation.ExtensionForPath(path);
        bool online = hostExtension is ".one" or ".onetoc2" && OneNoteOnlinePackage.Matches(header.Span);
        OfficePackageValidation.ValidatedDocumentResult? validation = null;
        int[]? oneNoteBoundaries = null;
        if (hostExtension is not null)
        {
            if (online)
                (_, oneNoteBoundaries) = await OneNoteOnlinePackage.ReadWithBoundariesAsync(input, hostExtension, limits, cancellationToken);
            else
                await HostFileValidation.ValidateAsync(input, hostExtension, limits.MaxDocumentBytes, cancellationToken);
        }
        else if (HostFileValidation.HasOneNoteSignature(header.Span))
            throw new InvalidDataException("A standalone OneNote file requires the matching extension.");
        // Creation also supports opaque host content. Detect ZIPs with a prefix
        // by their end record so they receive the same checks as ordinary ZIPs.
        else if (OfficeDocumentFormat.ForPath(path) is { } format &&
            (format.MacroEnabled || header.Span.StartsWith("PK"u8) || OfficePackageValidation.FindEnd(tail.Span) >= 0))
        {
            validation = await OfficePackageValidation.ValidateWholeFileAsync(input, path, limits.MaxDocumentBytes,
                cancellationToken, collectCollaborationIds);
        }
        return new(validation, hostExtension, online, oneNoteBoundaries);
    }

    private static async ValueTask<PreparedDocumentCreate> CreateFromOwnedGraphAsync(
        StoredDocument document, PreparedInput input, DocumentPackageRoot root, ReadOnlyMemory<byte> bytes,
        IReadOnlyCollection<DataElement> elements, ulong knowledge, DocumentSecurity security, IContentStore content,
        StorageLimits limits, CancellationToken cancellationToken, StreamedImport? streamed = null)
    {
        var (validation, hostExtension, online, _) = input;
        var (scope, index, cell, revision, _) = root;
        var resourceId = scope.ResourceId;
        var lifecycleGeneration = scope.LifecycleGeneration;
        var indexSerial = elements.Single(element => element.DataElementType == DataElementType.StorageIndexDataElementData).SerialNumber;
        var records = streamed?.Groups.Records ?? new List<IndexedElementMetadata>(elements.Count);
        var streamedBytes = streamed?.Groups.Elements.Sum(e => e.Payload.Length) ?? 0L;
        StorageLimits.Check("graph elements", (long)records.Count + elements.Count, limits.MaxGraphElements);
        StorageLimits.Check("graph bytes", checked(streamedBytes + elements.Sum(element => (long)element.Data!.Length)), limits.MaxGraphBytes);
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
        if (streamed is not null) descriptors.AddRange(streamed.Groups.Elements);
        var handlesById = descriptors.ToDictionary(element => element.Id, element => element.Payload);
        var payloadsByHandle = new Dictionary<ContentHandle, byte[]>(nonIndexElements.Length);
        for (int i = 0; i < nonIndexElements.Length; i++)
        {
            var element = nonIndexElements[i];
            var id = IndexedDocumentGraph.Capture(element.DataElementExtendedGuid);
            var handle = writtenHandles[i];
            handlesById.Add(id, handle);
            payloadsByHandle.TryAdd(handle, payloads[i].Bytes);
            descriptors.Add(new(id, (uint)element.DataElementType,
                new(element.SerialNumber.Guid, element.SerialNumber.Value), handle) { MappingSerials = [] });
        }
        var resolved = await IndexedDocumentGraph.ResolveFileCellAsync(scope, index, cell, revision,
            new IndexedGraphOverlaySource(scope, records), limits.GraphTraversalLimits(), cancellationToken);
        var groupsById = records.Where(r => r.ObjectGroupElement is not null)
            .ToDictionary(r => r.ObjectGroupElement!, r => r.Objects);
        var blobsById = records.Where(r => r.BlobMetadata is not null)
            .ToDictionary(r => r.BlobMetadata!.ElementId, r => r.BlobMetadata!);
        var chunkMap = IndexedDocumentGraph.BuildFileChunkMap(root, resolved.Bindings, groupsById, handlesById, blobsById,
            limits.MaxDocumentBytes, cancellationToken);
        string flatSha256;
        if (streamed is not null)
        {
            await streamed.Groups.VerifyAsync(chunkMap, streamed.Sha256, cancellationToken);
            flatSha256 = streamed.Sha256;
        }
        else
        {
            if (chunkMap.TotalLength != bytes.Length)
                throw new StorageCorruptionException("The initial graph disagrees with the submitted file length.");
            // The recorded graph and the file used for ZIP validation must describe
            // exactly the same bytes, including when a caller supplies a captured graph.
            foreach (var slice in chunkMap.Slices)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var source = bytes.Span.Slice(checked((int)slice.StartOffset), slice.Length);
                if (!source.SequenceEqual(payloadsByHandle[slice.ElementHandle].AsSpan(slice.OffsetInElement, slice.Length)))
                    throw new StorageCorruptionException("The initial graph disagrees with the submitted file bytes.");
            }
            flatSha256 = chunkMap.Slices.Length == 1 ? chunkMap.Slices[0].DataSha256 :
                Convert.ToHexStringLower(SHA256.HashData(bytes.Span));
        }
        var zipIndex = validation?.ToIndex(chunkMap);
        var zipIndexDigest = zipIndex?.ComputeDigest();
        var package = new DocumentPackage(resourceId, lifecycleGeneration, 1, DocumentPackage.CurrentReconstructionVersion, root,
            chunkMap.TotalLength, chunkMap.PackageDigest)
        {
            ContentSha256 = flatSha256,
            ZipIndexSha256 = zipIndexDigest,
            ZipCollaborationIdsSha256 = validation?.CollectsCollaborationIds == true
                ? zipIndex!.ComputeCollaborationIdsDigest(zipIndexDigest!) : null,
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
