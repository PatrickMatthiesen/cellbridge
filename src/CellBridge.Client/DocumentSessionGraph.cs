using System.Security.Cryptography;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using FileObject = CellBridge.FssHttpB.FileObjectGroupSerializer.FileObject;

namespace CellBridge.Client;

internal sealed class DocumentSessionGraph
{
    private readonly Dictionary<ExGuid, DataElement> _elements;

    private DocumentSessionGraph(Dictionary<ExGuid, DataElement> elements, DataElement index, ClientKnowledge knowledge,
        long size, bool provisionalIndex = false, QueryPageContext? completedPage = null)
    {
        _elements = elements;
        Index = index;
        Knowledge = knowledge;
        Size = size;
        _provisionalIndex = provisionalIndex;
        CompletedPage = completedPage;
    }

    private readonly bool _provisionalIndex;
    internal QueryPageContext? CompletedPage { get; }
    internal DataElement Index { get; }
    internal ClientKnowledge Knowledge { get; }
    internal long Size { get; }

    internal PartitionGraphSnapshot ReadFile() =>
        PartitionGraphSnapshot.FromOwnedElements(_elements, Index.DataElementExtendedGuid);

    internal readonly record struct QueryPageContext(string Partition, int Index)
    {
        internal Exception WrapReadFailure(string stage, StreamObjectHeaderStart.ReadFailure failure, Exception error)
        {
            string message = $"QueryChanges failed in {stage} ({Partition} partition, page index {Index}). " +
                $"Stream object header start reader buffer length {failure.BufferLength}, position {failure.Position}. " +
                error.Message;
            return error is EndOfStreamException
                ? new EndOfStreamException(message, error)
                : new InvalidDataException(message, error);
        }
    }

    internal sealed class QueryPages(DocumentSessionGraph? current, long maxBytes)
    {
        private readonly Dictionary<ExGuid, DataElement> _elements = current is null ? [] : new(current._elements);
        private long _size = current?.Size ?? 0;
        private bool _provisionalIndex = current?._provisionalIndex ?? false;

        internal bool Stage(IEnumerable<DataElement> elements)
        {
            bool progress = false;
            foreach (var element in elements)
            {
                if (_provisionalIndex && current is not null &&
                    element.DataElementExtendedGuid.Equals(current.Index.DataElementExtendedGuid))
                {
                    // The prior save returned a delta. A full query can contain
                    // mappings for other cells that changed while the save ran.
                    if (element.DataElementType != DataElementType.StorageIndexDataElementData ||
                        !element.SerialNumber.Equals(current.Index.SerialNumber))
                        throw new InvalidDataException("Query changed the type or serial of the applied storage index.");
                    StorageIndexPatch.Read(element);
                    _elements[element.DataElementExtendedGuid] = element;
                    _size += ElementSize(element) - ElementSize(current.Index);
                    CheckSize(_size, maxBytes);
                    _provisionalIndex = false;
                    progress = true;
                    continue;
                }

                if (!AddElement(_elements, element))
                    continue;
                _size += ElementSize(element);
                CheckSize(_size, maxBytes);
                progress = true;
            }
            return progress;
        }

        internal DocumentSessionGraph Complete(ExGuid selected, ClientKnowledge knowledge, QueryPageContext? page = null)
        {
            if (selected.IsNull || !_elements.TryGetValue(selected, out var index) ||
                index.DataElementType != DataElementType.StorageIndexDataElementData)
                throw new InvalidDataException("Query omitted the selected storage index.");

            // Only the selected index is needed for the next query or PutChanges.
            // Non-index elements may be advertised by knowledge or reused by a save.
            foreach (var other in _elements.Values.Where(element =>
                element.DataElementType == DataElementType.StorageIndexDataElementData &&
                !element.DataElementExtendedGuid.Equals(selected)).ToArray())
            {
                _elements.Remove(other.DataElementExtendedGuid);
                _size -= ElementSize(other);
            }
            return new(_elements, index, knowledge, _size, _provisionalIndex && ReferenceEquals(current?.Index, index), page);
        }
    }

    private readonly record struct SaveChunk(ReadOnlyMemory<byte> Content, FileChunkSlice? Retained = null)
    {
        public (int Length, string Sha256) Digest => Retained is { } slice
            ? (slice.Length, slice.DataSha256)
            : (Content.Length, Convert.ToHexStringLower(SHA256.HashData(Content.Span)));
    }

    private readonly record struct EditChunk(long Offset, int Length, ReadOnlyMemory<byte> Literal = default,
        FileChunkSlice? Retained = null)
    {
        internal SaveChunk Read(CompositePackageStream view, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (Retained is { } slice) return new(default, slice);
            if (!Literal.IsEmpty) return new(Literal);

            var bytes = GC.AllocateUninitializedArray<byte>(Length);
            view.Position = Offset;
            view.ReadExactly(bytes);
            return new(bytes);
        }
    }

    private sealed record RetainedChunks(ExGuid BaseRevision, HashSet<Guid> Namespaces,
        Dictionary<(int Length, string Sha256), FileChunkSlice> ByDigest);

    // Formula results must use the exact same cache key before and after the
    // save is published, without hashing the unchanged portions of the ZIP.
    internal static string ComputeEditDigest(CompositePackageStream edit)
    {
        using var view = edit.CreateIndependentView();
        return ChunkTreeDigest.Compute(PlanEditChunks(edit, default).Select(chunk => chunk.Read(view, default).Digest));
    }

    internal (FsshttpbCellRequest Request, string PackageDigest) CreateSave(CellId cell, byte[] package, long maxBytes) =>
        BuildSave(Index, cell, package.Length, ChunkPackage(package), maxBytes, this);

    internal static (FsshttpbCellRequest Request, string PackageDigest) CreateDeltaSave(DataElement index, CellId cell,
        CompositePackageStream edit, long maxBytes, CancellationToken cancellationToken)
    {
        // Inspect the retained bindings before reading any cut edges or assigning IDs.
        var plan = PlanEditChunks(edit, cancellationToken);
        var baseRevision = ExGuid.Null;
        var namespaces = new HashSet<Guid>();
        var byDigest = new Dictionary<(int Length, string Sha256), FileChunkSlice>();
        foreach (var chunk in plan)
        {
            if (chunk.Retained is not { LeafNodeObjectId: { } leaf } slice)
                continue;
            if (!slice.CanReuseObjectGroup && baseRevision.IsNull)
            {
                // Other declarations in a retained group can depend on groups we are
                // replacing, or be shadowed in the parent revision. Inherit those
                // effective bindings without relisting their groups.
                if (edit.ParentPackage?.Root.Revision is not { } parent || IndexedDocumentGraph.IsNull(parent))
                    throw new InvalidDataException("A mixed object group requires a selected parent revision.");
                baseRevision = IndexedDocumentGraph.Restore(parent);
            }
            namespaces.Add(slice.DataGroupElement.Guid);
            namespaces.Add(slice.DataObjectId.Guid);
            namespaces.Add(leaf.Guid);
            byDigest.TryAdd((slice.Length, slice.DataSha256), slice);
        }
        using var view = edit.CreateIndependentView();
        return BuildSave(index, cell, edit.Length, plan.Select(chunk => chunk.Read(view, cancellationToken)),
            maxBytes, null, new(baseRevision, namespaces, byDigest));
    }

    private static (FsshttpbCellRequest Request, string PackageDigest) BuildSave(DataElement index, CellId cell, long length,
        IEnumerable<SaveChunk> chunks, long maxBytes, DocumentSessionGraph? current, RetainedChunks? reuse = null)
    {
        var updateId = Guid.NewGuid();
        var indexId = new ExGuid(1, updateId);
        var revision = new ExGuid(2, updateId);
        var cellManifest = new ExGuid(3, updateId);
        var revisionManifest = new ExGuid(4, updateId);
        var rootGroup = new ExGuid(5, updateId);
        var rootObject = new ExGuid(6, updateId);
        var mappings = StorageIndexPatch.Read(index);
        var manifest = mappings.Single(mapping => mapping.Type == StreamObjectTypeHeaderStart.StorageIndexManifestMapping);
        var updates = new StorageIndexMapping[]
        {
            manifest,
            new(StreamObjectTypeHeaderStart.StorageIndexCellMapping, null, cell, cellManifest, new(updateId, 1)),
            new(StreamObjectTypeHeaderStart.StorageIndexRevisionMapping, revision, null, revisionManifest, new(updateId, 2)),
        };

        var elements = new DataElementPackage();
        var groups = new HashSet<ExGuid>();
        var leaves = new List<ExGuid>();
        var merkleLeaves = new List<(int Length, string Sha256)>();
        var baseRevision = reuse?.BaseRevision ?? ExGuid.Null;
        var renamedChunks = new Dictionary<Guid, Guid>();
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        foreach (var part in chunks)
        {
            var digest = part.Digest;
            merkleLeaves.Add(digest);
            var retained = part.Retained;
            if (retained is null && reuse is not null && reuse.ByDigest.TryGetValue(digest, out var matching))
                retained = matching;
            if (retained is { LeafNodeObjectId: { } leafId, LeafNodeGroupElement: { } groupId })
            {
                leaves.Add(IndexedDocumentGraph.Restore(leafId));
                if (baseRevision.IsNull)
                    groups.Add(IndexedDocumentGraph.Restore(groupId));
                continue;
            }
            var chunk = FileContentPartitionBuilder.IdentifyChunk(hash, part.Content.Span);
            if (!baseRevision.IsNull || reuse?.Namespaces.Contains(chunk.Id) == true)
            {
                // A fresh namespace keeps new definitions from shadowing an inherited
                // object or colliding with a declaration in a relisted group.
                if (!renamedChunks.TryGetValue(chunk.Id, out var id))
                    renamedChunks.Add(chunk.Id, id = Guid.NewGuid());
                chunk = new(id);
            }
            leaves.Add(chunk.Leaf);
            if (groups.Add(chunk.Group) && current?._elements.ContainsKey(chunk.Group) != true)
                elements.DataElements.Add(chunk.CreateGroup(part.Content, SerialNumber.Null));
        }
        var packageDigest = ChunkTreeDigest.Compute(merkleLeaves);
        elements.DataElements.Add(BuildGroup(rootGroup,
            new FileObject(rootObject, FsshttpdNodeSerializer.SerializeSimpleRoot((ulong)length), leaves)));
        elements.DataElements.Add(StorageManifestBuilder.BuildCellManifestDataElement(cellManifest, SerialNumber.Null, revision));
        elements.DataElements.Add(StorageManifestBuilder.BuildRevisionManifestDataElement(revisionManifest, SerialNumber.Null,
            revision, baseRevision, new(2, StorageManifestBuilder.RootExtendedGuid), rootObject, groups.Prepend(rootGroup)));
        var applied = new DataElement(DataElementType.StorageIndexDataElementData, indexId, new(updateId, 1))
        {
            Data = StorageIndexPatch.Merge(mappings, updates),
        };
        // A server-assigned serial takes 24 more bytes than a null serial.
        CheckSize((current is null ? 0 : current.Size - ElementSize(index)) + ElementSize(applied) +
            elements.DataElements.Sum(element => ElementSize(element) + 24), maxBytes);
        elements.DataElements.Add(new(DataElementType.StorageIndexDataElementData, indexId, SerialNumber.Null)
        {
            Data = StorageIndexPatch.Serialize(updates),
        });
        elements.DataElements.Add(index);

        return (new()
        {
            DataElementPackage = elements,
            SubRequests =
            {
                new(RequestTypes.PutChanges)
                {
                    RequestId = 1,
                    Data = new PutChangesSubRequestData
                    {
                        StorageIndex = indexId,
                        ExpectedStorageIndex = index.DataElementExtendedGuid,
                        HasAdditionalFlags = true,
                        AdditionalFlagsBits = 1,
                    },
                },
            },
        }, packageDigest);
    }

    private static IEnumerable<SaveChunk> ChunkPackage(ReadOnlyMemory<byte> package)
    {
        foreach (var (offset, length) in ZipChunking.PlanChunks(package.Span))
            yield return new(package.Slice(offset, length));
    }

    private static IEnumerable<EditChunk> PlanEditChunks(CompositePackageStream edit, CancellationToken cancellationToken)
    {
        var map = edit.ParentChunkMap;
        const int alignment = ZipChunking.DefaultMinAlignedRecordSize;
        EditChunk? pending = null;
        long position = 0;
        foreach (var segment in edit.Segments)
        {
            int consumed = 0;
            while (consumed < segment.Length)
            {
                cancellationToken.ThrowIfCancellationRequested();
                int count = Math.Min(segment.Length - consumed, FsshttpdChunker.DefaultChunkSize);
                FileChunkSlice? retained = null;
                if (segment.IsSource)
                {
                    long start = segment.SourceOffset + consumed;
                    var slice = map.Slices[map.FindSliceIndex(start)];
                    if (start == slice.StartOffset && slice.Length <= segment.Length - consumed &&
                        slice.LeafNodeObjectId is not null && slice.LeafNodeGroupElement is not null)
                    {
                        retained = slice;
                        count = slice.Length;
                    }
                    else
                    {
                        // Only the surviving edge of a cut leaf needs new framing.
                        count = (int)Math.Min(count, slice.StartOffset + slice.Length - start);
                    }
                }
                var chunk = new EditChunk(position, count, segment.IsSource ? default : segment.Literal.Slice(consumed, count), retained);
                consumed += count;
                position += count;

                // Pack adjacent small edits and cut edges into one new leaf.
                // Keep whole parent leaves, large records and the final ZIP
                // directory separate so subsequent edits can reuse them.
                bool separate = retained is not null || !segment.CanPackXml || count >= alignment;
                if (pending is { } previous)
                {
                    if (!separate && count <= alignment - previous.Length)
                    {
                        pending = new(previous.Offset, previous.Length + count);
                        continue;
                    }
                    yield return previous;
                    pending = null;
                }
                if (separate) yield return chunk;
                else pending = chunk;
            }
        }
        if (pending is { } last) yield return last;
    }

    internal DocumentSessionGraph ApplySave(FsshttpbCellRequest request, FsshttpbResponse response,
        PutChangesSubResponseData save, long maxBytes)
    {
        var indexId = save.PutChangesResponse?.AppliedStorageIndexID;
        if (indexId is null || indexId.IsNull)
            throw new InvalidDataException("Save omitted its applied storage index identifier.");
        DataElement? delta = null;
        foreach (var element in response.DataElementPackage?.DataElements ?? [])
        {
            if (!element.DataElementExtendedGuid.Equals(indexId))
                continue;
            if (delta is not null || element.DataElementType != DataElementType.StorageIndexDataElementData)
                throw new InvalidDataException("Save returned a duplicate or invalid applied storage index element.");
            delta = element;
        }
        if (delta is null || delta.SerialNumber.IsNull)
            throw new InvalidDataException("Save omitted its applied storage index element or serial.");

        var mappings = StorageIndexPatch.Read(Index).ToDictionary(MappingKey);
        foreach (var mapping in StorageIndexPatch.Read(delta))
            mappings[MappingKey(mapping)] = mapping;
        var index = new DataElement(DataElementType.StorageIndexDataElementData, indexId, delta.SerialNumber)
        {
            Data = StorageIndexPatch.Serialize(mappings.Values),
        };

        var serials = ReadAssignments(save.SerialNumberReassignAllBytes);
        var elements = new Dictionary<ExGuid, DataElement>(_elements);
        elements.Remove(Index.DataElementExtendedGuid);
        long size = Size - ElementSize(Index) + ElementSize(index);
        foreach (var element in request.DataElementPackage!.DataElements)
        {
            if (element.DataElementType == DataElementType.StorageIndexDataElementData)
                continue;
            if (!serials.TryGetValue(element.DataElementExtendedGuid, out var serial) || serial.IsNull)
                throw new InvalidDataException("Save omitted a data element serial reassignment.");
            var admitted = new DataElement(element.DataElementType, element.DataElementExtendedGuid, serial) { Data = element.Data };
            if (AddElement(elements, admitted))
                size += ElementSize(admitted);
        }
        CheckSize(size, maxBytes);
        _ = ReadKnowledge(save.KnowledgeBytes);
        // Advertise both previously retained and newly admitted payloads. Leave
        // the provisional index out so the next query sends the full mapping set.
        var knowledge = ClientKnowledge.FromElements(elements.Values);
        AddElement(elements, index);
        return new(elements, index, knowledge, size, provisionalIndex: true);
    }

    internal static ClientKnowledge ReadKnowledge(byte[]? bytes) =>
        bytes is { Length: > 0 } ? ClientKnowledge.Deserialize(new(bytes)) :
            throw new InvalidDataException("Cell response omitted its knowledge.");

    private static (StreamObjectTypeHeaderStart, ExGuid?, CellId?) MappingKey(StorageIndexMapping mapping) =>
        (mapping.Type, mapping.Revision, mapping.Cell);

    private static long ElementSize(DataElement element) => element.GetSerializedLength();

    private static void CheckSize(long size, long maxBytes)
    {
        if (size > maxBytes)
            throw new InvalidDataException("The document session graph exceeds its configured byte limit.");
    }

    private static bool AddElement(Dictionary<ExGuid, DataElement> elements, DataElement incoming)
    {
        if (elements.TryAdd(incoming.DataElementExtendedGuid, incoming))
            return true;

        var existing = elements[incoming.DataElementExtendedGuid];
        if (existing.DataElementType != incoming.DataElementType || !existing.SerialNumber.Equals(incoming.SerialNumber))
            throw new InvalidDataException("A data element identifier was reused with a different type or serial.");

        // A query can serialize an already applied mapping set in a different order.
        bool equivalent = incoming.DataElementType == DataElementType.StorageIndexDataElementData
            ? StorageIndexPatch.Read(existing).ToHashSet().SetEquals(StorageIndexPatch.Read(incoming))
            : existing.Data.AsSpan().SequenceEqual(incoming.Data);
        if (!equivalent)
            throw new InvalidDataException("A data element identifier was reused with different content.");
        return false;
    }

    private static Dictionary<ExGuid, SerialNumber> ReadAssignments(byte[]? data)
    {
        var assigned = new Dictionary<ExGuid, SerialNumber>();
        var reader = new BinaryReaderEx(data ?? throw new InvalidDataException("Save omitted serial assignments."));
        var header = StreamObjectHeaderStart.Parse(reader);
        var body = new BinaryReaderEx(reader.ReadMemory(header.Length));
        if (header.Type != StreamObjectTypeHeaderStart.PutChangesResponseSerialNumberReassignAll ||
            !SerialNumber.Deserialize(body).IsNull || body.Remaining != 0)
            throw new InvalidDataException("Save returned an unsupported shared serial assignment.");

        while (reader.Remaining > 0)
        {
            header = StreamObjectHeaderStart.Parse(reader);
            if (header.Type != StreamObjectTypeHeaderStart.PutChangesResponseSerialNumberReassign)
                throw new InvalidDataException("Save returned an unknown serial assignment object.");
            body = new BinaryReaderEx(reader.ReadMemory(header.Length));
            var id = ExGuid.Deserialize(body);
            var serial = SerialNumber.Deserialize(body);
            if (body.Remaining != 0 || !assigned.TryAdd(id, serial))
                throw new InvalidDataException("Save returned a malformed serial assignment.");
        }
        return assigned;
    }

    private static DataElement BuildGroup(ExGuid group, params FileObject[] objects) =>
        new(DataElementType.ObjectGroupDataElementData, group, SerialNumber.Null)
        {
            Data = FileObjectGroupSerializer.Serialize(objects),
        };
}
