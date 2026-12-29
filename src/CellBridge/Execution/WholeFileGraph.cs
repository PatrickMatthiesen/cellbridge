using System.Collections.Immutable;
using System.Security.Cryptography;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>Fresh immutable graph identities for a complete package, retaining its original file cell.</summary>
internal sealed class WholeFileGraph(IndexedCellId cell)
{
    private static ExGuid Fresh() => new(1, Guid.NewGuid());

    private readonly StorageManifestBuilder.StableIdentity identity = new(Fresh(), Fresh(), Fresh(), Fresh(),
        Fresh(), Fresh(), Fresh(), IndexedDocumentGraph.Restore(cell), Guid.NewGuid());

    internal ImmutableArray<IndexedMappingKey> MappingKeys =>
    [
        new(IndexedMappingKind.Manifest), new(IndexedMappingKind.Cell, Cell: cell),
        new(IndexedMappingKind.Revision, Revision: IndexedDocumentGraph.Capture(identity.RevisionId)),
    ];

    internal async ValueTask<(FsshttpbCellSubRequest Operation, DataElementPackage Package)> BuildAsync(
        ulong requestId, Stream bytes, ulong knowledge, IndexedPartitionSavePreparer.ValidatedWholeFile file,
        CancellationToken ct)
    {
        var imported = await FileContentPartitionBuilder.BuildChunkedQueryChangesResponseAsync(requestId, bytes,
            identity, knowledge, file.ValidatedZip?.ChunkBoundaries ?? [], ct,
            file.Streamed is null ? null : file.Streamed.AddAsync);
        var index = ((QueryChangesSubResponseData)imported.SubResponses[0].Data!).StorageIndexExtendedGuid;
        var operation = new FsshttpbCellSubRequest(RequestTypes.PutChanges)
        { RequestId = requestId, Data = new PutChangesSubRequestData { StorageIndex = index } };
        return (operation, imported.DataElementPackage!);
    }

    internal async ValueTask<(FsshttpbCellSubRequest Operation, DataElementPackage Package, string PackageDigest)>
        BuildFromOneNoteDeltaAsync(ulong requestId, ChunkMapStream previousChunks, OneNoteOnlinePackage.DeltaPlan plan,
            CancellationToken ct)
    {
        var map = previousChunks.ChunkMap;
        var leaves = new List<ExGuid>();
        var merkleLeaves = new List<(int Length, string Sha256)>();
        var newGroups = new List<DataElement>();
        var allGroupIds = new List<ExGuid> { identity.ObjectGroupGuid };
        var seenGroups = new HashSet<ExGuid> { identity.ObjectGroupGuid };
        ulong nextSerial = 5;
        SerialNumber NextSerial() => new(identity.SerialGuid, nextSerial++);

        void EmitChunked(ReadOnlyMemory<byte> bytes)
        {
            int offset = 0;
            while (offset < bytes.Length)
            {
                int take = Math.Min(bytes.Length - offset, FsshttpdChunker.DefaultChunkSize);
                var slice = bytes.Slice(offset, take);
                offset += take;
                var chunk = new FileContentPartitionBuilder.ChunkIdentity(Guid.NewGuid());
                leaves.Add(chunk.Leaf);
                merkleLeaves.Add((take, Convert.ToHexStringLower(SHA256.HashData(slice.Span))));
                if (seenGroups.Add(chunk.Group))
                {
                    newGroups.Add(chunk.CreateGroup(slice, NextSerial()));
                    allGroupIds.Add(chunk.Group);
                }
            }
        }

        // Metadata + BLOB directory always sits in its own leading chunk(s).
        EmitChunked(plan.HeaderAndMetadata);

        foreach (var blob in plan.Blobs)
        {
            ct.ThrowIfCancellationRequested();
            if (!blob.FromPrevious)
            {
                EmitChunked(blob.Literal);
                continue;
            }

            int consumed = 0;
            while (consumed < blob.Length)
            {
                ct.ThrowIfCancellationRequested();
                long srcStart = blob.PreviousOffset + consumed;
                var slice = map.Slices[map.FindSliceIndex(srcStart)];
                if (srcStart == slice.StartOffset && slice.Length <= blob.Length - consumed &&
                    slice.CanReuseObjectGroup && slice.LeafNodeObjectId is { } leafObj &&
                    slice.LeafNodeGroupElement is { } leafGroup)
                {
                    // Reuse the stored immutable attachment chunk without reading or rewriting its bytes.
                    leaves.Add(IndexedDocumentGraph.Restore(leafObj));
                    merkleLeaves.Add((slice.Length, slice.DataSha256));
                    var groupGuid = IndexedDocumentGraph.Restore(leafGroup);
                    if (seenGroups.Add(groupGuid)) allGroupIds.Add(groupGuid);
                    consumed += slice.Length;
                }
                else
                {
                    int take = (int)Math.Min(blob.Length - consumed,
                        Math.Min(FsshttpdChunker.DefaultChunkSize, slice.StartOffset + slice.Length - srcStart));
                    var cutBytes = GC.AllocateUninitializedArray<byte>(take);
                    previousChunks.Position = srcStart;
                    await previousChunks.ReadExactlyAsync(cutBytes, ct);
                    EmitChunked(cutBytes);
                    consumed += take;
                }
            }
        }

        var packageDigest = ChunkTreeDigest.Compute(merkleLeaves);
        var rootGroupData = FileObjectGroupSerializer.Serialize(
        [
            new(identity.ObjectGuid, FsshttpdNodeSerializer.SerializeSimpleRoot((ulong)plan.TotalLength), leaves),
        ]);

        var indexId = Fresh();
        var elements = new DataElementPackage();
        elements.DataElements.Add(StorageManifestBuilder.BuildStorageIndexDataElement(
            indexId, NextSerial(),
            identity.StorageManifestGuid, NextSerial(),
            identity.CellId, identity.CellManifestGuid, NextSerial(),
            identity.RevisionId, identity.RevisionManifestGuid, NextSerial()));
        elements.DataElements.Add(StorageManifestBuilder.BuildStorageManifestDataElement(
            identity.StorageManifestGuid, NextSerial(),
            new(2, StorageManifestBuilder.RootExtendedGuid), identity.CellId));
        elements.DataElements.Add(StorageManifestBuilder.BuildCellManifestDataElement(
            identity.CellManifestGuid, NextSerial(), identity.RevisionId));
        elements.DataElements.Add(StorageManifestBuilder.BuildRevisionManifestDataElement(
            identity.RevisionManifestGuid, NextSerial(), identity.RevisionId, ExGuid.Null,
            new(2, StorageManifestBuilder.RootExtendedGuid), identity.ObjectGuid, allGroupIds));
        elements.DataElements.Add(new(DataElementType.ObjectGroupDataElementData, identity.ObjectGroupGuid, NextSerial())
        {
            Data = rootGroupData,
        });
        foreach (var group in newGroups)
            elements.DataElements.Add(group);

        var operation = new FsshttpbCellSubRequest(RequestTypes.PutChanges)
        {
            RequestId = requestId,
            Data = new PutChangesSubRequestData { StorageIndex = indexId },
        };
        return (operation, elements, packageDigest);
    }

    // Office sends a delta against its last accepted manifest and cell. Retain the
    // unmodified client elements, including the groups that a later save may reuse.
    // Only the fresh revision manifest selects the rewritten file as the current root.
    internal async ValueTask<(FsshttpbCellSubRequest Operation, DataElementPackage Elements, string PackageDigest)>
        ReplaceFileRootFromDeltaAsync(
            IndexedGraphScope scope, ulong requestId,
            ChunkMapStream candidateStream, MacroPackagePreservation.PreservedDeltaPlan plan,
            PutChangesSubRequestData put, IReadOnlyDictionary<ExtendedId, DataElement> incoming,
            IReadOnlyList<StorageIndexMapping> updates, ExtendedId revision, CancellationToken ct)
    {
        var mapping = updates.SingleOrDefault(m => m.Revision is not null && IndexedDocumentGraph.Capture(m.Revision) == revision);
        if (mapping is null || !incoming.TryGetValue(IndexedDocumentGraph.Capture(mapping.Target), out var submitted))
            throw new InvalidDataException("A normalized macro save requires a new file revision.");
        var client = IndexedGraphRecords.ReadRevision(submitted);

        var map = candidateStream.ChunkMap;
        const int alignment = ZipChunking.DefaultMinAlignedRecordSize;
        var leaves = new List<ExGuid>();
        var merkleLeaves = new List<(int Length, string Sha256)>();
        var generatedGroups = new List<DataElement>();
        ulong nextSerial = 5;
        SerialNumber NextSerial() => new(identity.SerialGuid, nextSerial++);

        using var pending = new MemoryStream();
        void FlushPending()
        {
            if (pending.Length == 0) return;
            EmitNewChunk(pending.ToArray());
            pending.SetLength(0);
        }

        void EmitNewChunk(ReadOnlyMemory<byte> chunkBytes)
        {
            // Use a fresh namespace GUID so generated chunks never collide with inherited
            // objects in client.BaseRevision or client.ObjectGroups.
            var chunk = new FileContentPartitionBuilder.ChunkIdentity(Guid.NewGuid());
            leaves.Add(chunk.Leaf);
            merkleLeaves.Add((chunkBytes.Length, Convert.ToHexStringLower(SHA256.HashData(chunkBytes.Span))));
            generatedGroups.Add(chunk.CreateGroup(chunkBytes, NextSerial()));
        }

        void AppendNewBytes(ReadOnlyMemory<byte> bytes, bool canPackXml)
        {
            int offset = 0;
            while (offset < bytes.Length)
            {
                int take = Math.Min(bytes.Length - offset, FsshttpdChunker.DefaultChunkSize);
                var slice = bytes.Slice(offset, take);
                offset += take;
                bool separate = !canPackXml || take >= alignment;
                if (!separate)
                {
                    if (pending.Length > 0 && pending.Length + take > alignment)
                        FlushPending();
                    pending.Write(slice.Span);
                    if (pending.Length >= alignment) FlushPending();
                }
                else
                {
                    FlushPending();
                    EmitNewChunk(slice);
                }
            }
        }

        foreach (var segment in plan.Segments)
        {
            ct.ThrowIfCancellationRequested();
            if (!segment.FromCandidate)
            {
                AppendNewBytes(segment.Literal, segment.CanPackXml);
                continue;
            }

            long consumed = 0;
            while (consumed < segment.Length)
            {
                ct.ThrowIfCancellationRequested();
                long srcStart = segment.CandidateOffset + consumed;
                var slice = map.Slices[map.FindSliceIndex(srcStart)];
                if (srcStart == slice.StartOffset && slice.Length <= segment.Length - consumed)
                {
                    // Reuse the existing immutable chunk leaf directly without reading its bytes.
                    FlushPending();
                    leaves.Add(IndexedDocumentGraph.Restore(slice.LeafNodeObjectId ?? slice.DataObjectId));
                    merkleLeaves.Add((slice.Length, slice.DataSha256));
                    consumed += slice.Length;
                }
                else
                {
                    int take = (int)Math.Min(segment.Length - consumed,
                        Math.Min(FsshttpdChunker.DefaultChunkSize, slice.StartOffset + slice.Length - srcStart));
                    var cutBytes = GC.AllocateUninitializedArray<byte>(take);
                    candidateStream.Position = srcStart;
                    await candidateStream.ReadExactlyAsync(cutBytes, ct);
                    AppendNewBytes(cutBytes, segment.CanPackXml);
                    consumed += take;
                }
            }
        }
        FlushPending();

        var packageDigest = ChunkTreeDigest.Compute(merkleLeaves);
        var rootGroupData = FileObjectGroupSerializer.Serialize(
        [
            new(identity.ObjectGuid, FsshttpdNodeSerializer.SerializeSimpleRoot((ulong)plan.TotalLength), leaves),
        ]);
        var rootGroup = new DataElement(DataElementType.ObjectGroupDataElementData, identity.ObjectGroupGuid, NextSerial())
        {
            Data = rootGroupData,
        };
        generatedGroups.Add(rootGroup);

        var elements = new DataElementPackage();
        foreach (var element in incoming.Values)
            if (!element.DataElementExtendedGuid.Equals(put.StorageIndex) && !element.DataElementExtendedGuid.Equals(mapping.Target))
                elements.DataElements.Add(element);
        var groups = client.ObjectGroups.ToHashSet();
        foreach (var group in generatedGroups)
            if (groups.Add(group.DataElementExtendedGuid)) elements.DataElements.Add(group);

        var manifestSerial = NextSerial();
        var target = NormalizedRevisionTarget(scope, mapping, manifestSerial);
        var roots = client.Roots.Select(r => r.Root.Value == 2 && r.Root.Guid == StorageManifestBuilder.RootExtendedGuid
            ? r with { Object = identity.ObjectGuid } : r);
        elements.DataElements.Add(StorageManifestBuilder.BuildRevisionManifestDataElement(
            target, manifestSerial, client.Revision, client.BaseRevision, roots, groups));

        var indexId = Fresh();
        var index = new DataElement(DataElementType.StorageIndexDataElementData, indexId, NextSerial())
        {
            Data = StorageIndexPatch.Serialize(updates.Select(update => update == mapping
                ? update with { Target = target, Serial = manifestSerial } : update)),
        };
        elements.DataElements.Add(index);

        var operation = new FsshttpbCellSubRequest(RequestTypes.PutChanges)
        {
            RequestId = requestId,
            Data = new PutChangesSubRequestData
            {
                StorageIndex = indexId,
                ExpectedStorageIndex = put.ExpectedStorageIndex,
                Flags = put.Flags,
                AdditionalFlagsBits = put.AdditionalFlagsBits,
            },
        };
        return (operation, elements, packageDigest);
    }

    // The fresh mapping serial lets a later save identify the exact accepted client mapping
    // from the persisted target without storing a separate mapping for the discarded manifest.
    internal static ExGuid NormalizedRevisionTarget(IndexedGraphScope scope, StorageIndexMapping mapping, SerialNumber serial)
    {
        var writer = new BinaryWriterEx();
        writer.WriteBytes("CellBridge.VbaPreservedRevision.v1"u8);
        writer.WriteBytes(scope.ResourceId.ToByteArray());
        writer.WriteInt64(scope.LifecycleGeneration);
        writer.WriteInt32(scope.TargetPartition);
        serial.Serialize(writer);
        writer.WriteBytes(StorageIndexPatch.Serialize([mapping]));
        return new(1, new Guid(SHA256.HashData(writer.ToArray()).AsSpan(0, 16)));
    }
}
