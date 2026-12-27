using System.Collections.Immutable;
using CellBridge.FssHttpB;

namespace CellBridge.Storage.Abstractions;

public static partial class IndexedDocumentGraph
{
    /// <summary>
    /// Builds an ordered <see cref="FileChunkMap"/> purely from indexed graph metadata
    /// without reading any object-group or BLOB payloads from the content store.
    /// Enforces the exact same cycle, depth, visit, node-size, and byte-limit checks
    /// as full graph materialization.
    /// </summary>
    internal static FileChunkMap BuildFileChunkMap(
        DocumentPackageRoot root,
        IEnumerable<IndexedObjectBinding> bindings,
        IReadOnlyDictionary<ExtendedId, ImmutableArray<IndexedObjectDefinition>> groups,
        IReadOnlyDictionary<ExtendedId, ContentHandle> elementHandles,
        IReadOnlyDictionary<ExtendedId, IndexedBlobMetadata> blobs,
        long maxBytes,
        CancellationToken cancellationToken = default)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxBytes);
        var objects = new Dictionary<ExtendedId, IndexedObjectDefinition>();
        foreach (var binding in FileBindings(root, bindings))
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (!groups.TryGetValue(binding.GroupElement, out var group) || group.IsDefault)
                throw new StorageCorruptionException("Resolved object group metadata is missing.");
            if (binding.ObjectOrdinal < 0 || binding.ObjectOrdinal >= group.Length)
                throw new StorageCorruptionException("Resolved object ordinal is outside its group.");
            var def = group[binding.ObjectOrdinal];
            if (def.Scope != root.Scope || def.GroupElement != binding.GroupElement || def.Ordinal != binding.ObjectOrdinal ||
                def.ObjectId != binding.Key.ObjectId || def.ObjectPartitionId != binding.Key.ObjectPartitionId)
                throw new StorageCorruptionException("Resolved object binding disagrees with its immutable group.");
            if (!objects.TryAdd(def.ObjectId, def))
                throw new InvalidDataException("Duplicate resolved file object.");
        }

        var slices = ImmutableArray.CreateBuilder<FileChunkSlice>();
        var active = new HashSet<ExtendedId>();
        long length = 0;
        int visits = 0;
        Visit(root.RootObject, null);
        return new FileChunkMap(length, slices.ToImmutable());

        void Visit(ExtendedId objectId, IndexedObjectDefinition? parentLeaf)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (++visits > 1_000_000)
                throw new InvalidDataException("Object graph traversal limit exceeded.");
            if (!objects.TryGetValue(objectId, out var def))
                throw new InvalidDataException($"Object reference {Restore(objectId)} is unresolved.");
            if (!active.Add(objectId))
                throw new InvalidDataException($"Object graph contains a cycle at {Restore(objectId)}.");
            if (active.Count > 256)
                throw new InvalidDataException("Object graph nesting limit exceeded.");

            bool rawDataChild = ObjectGroupGraph.IsRawDataChild(parentLeaf is not null, def.ObjectReferences.Length, def.CellReferences.Length);
            ObjectGroupPayloadKind? nodeKind;
            ulong? representedSize;
            bool malformed;
            int dataOffset = 0;
            int dataLength = 0;
            string? dataSha256 = null;
            ContentHandle? elementHandle = null;

            if (def.BlobElement is { } blobId)
            {
                if (!blobs.TryGetValue(blobId, out var blobMeta))
                    throw new StorageCorruptionException("Missing indexed metadata for referenced file BLOB.");
                if (!elementHandles.TryGetValue(blobId, out elementHandle))
                    throw new StorageCorruptionException("Missing element descriptor for referenced file BLOB.");
                nodeKind = blobMeta.NodeKind;
                representedSize = blobMeta.NodeRepresentedDataSize;
                malformed = blobMeta.NodeMalformed;
                dataOffset = blobMeta.DataOffset;
                dataLength = blobMeta.DataLength;
                dataSha256 = blobMeta.DataSha256;
            }
            else
            {
                if (!elementHandles.TryGetValue(def.GroupElement, out elementHandle))
                    throw new StorageCorruptionException("Missing element descriptor for referenced object group.");
                nodeKind = def.NodeKind;
                representedSize = def.NodeRepresentedDataSize;
                malformed = def.NodeMalformed;
                if (def.ObjectReferences.IsEmpty)
                {
                    if (def.InlineContentOffset is null || def.InlineContentLength is null || def.InlineContentSha256 is null)
                        throw new StorageCorruptionException("Missing indexed inline content metadata for file leaf object.");
                    dataOffset = def.InlineContentOffset.Value;
                    dataLength = def.InlineContentLength.Value;
                    dataSha256 = def.InlineContentSha256;
                }
            }

            if (!rawDataChild && malformed)
                throw new InvalidDataException("Malformed FSSHTTPD file node object.");
            if (rawDataChild)
                representedSize = null;
            if (representedSize is { } declared && declared > (ulong)maxBytes)
                throw new GraphMaterializationLimitException(maxBytes);

            long before = length;
            if (def.ObjectReferences.IsEmpty)
            {
                if (dataLength > maxBytes - length)
                    throw new GraphMaterializationLimitException(maxBytes);
                if (dataLength != 0)
                {
                    var dataParent = rawDataChild ? parentLeaf : null;
                    slices.Add(new FileChunkSlice(length, dataLength, elementHandle!, dataOffset, dataSha256!,
                        def.ObjectId, def.GroupElement, dataParent?.ObjectId, dataParent?.GroupElement)
                    {
                        CanReuseObjectGroup = dataParent is not null &&
                            dataParent.GroupElement == def.GroupElement && groups[def.GroupElement].Length == 2 &&
                            dataParent.CellReferences.IsEmpty && dataParent.BlobElement is null && def.BlobElement is null,
                    });
                }
                length += dataLength;
            }
            else
            {
                bool isLeafWrapper = representedSize.HasValue && ObjectGroupGraph.IsLeafWrapper(nodeKind, def.ObjectReferences.Length);
                foreach (var reference in def.ObjectReferences)
                    Visit(reference, isLeafWrapper ? def : null);
            }

            ulong materialized = (ulong)(length - before);
            if (representedSize is { } expected && expected != materialized)
                throw new InvalidDataException(
                    $"Object {Restore(objectId)} represents {expected} bytes but its references materialize {materialized} bytes.");
            active.Remove(objectId);
        }
    }

    /// <summary>
    /// Resolves a package's <see cref="FileChunkMap"/> from repository metadata alone (zero content-store reads).
    /// </summary>
    internal static async ValueTask<FileChunkMap> LoadPackageChunkMapAsync(
        DocumentPackageRoot root,
        IEnumerable<IndexedObjectBinding> bindings,
        IIndexedSaveSource source,
        StorageLimits limits,
        CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        var fileBindings = FileBindings(root, bindings).ToArray();
        var groupIds = fileBindings.Select(b => b.GroupElement).Distinct().ToArray();
        StorageLimits.Check("graph elements", groupIds.Length, limits.MaxGraphElements);

        var groups = new Dictionary<ExtendedId, ImmutableArray<IndexedObjectDefinition>>(groupIds.Length);
        if (source is IIndexedGroupBatchSource batchSource && groupIds.Length > 0)
        {
            foreach (var batch in groupIds.Chunk(256))
            {
                var read = await batchSource.ReadGroupsAsync(root.Scope, batch, ct);
                foreach (var id in batch)
                {
                    if (!read.TryGetValue(id, out var defs) || defs.IsDefault)
                        throw new StorageCorruptionException("Package lookup is missing object group metadata.");
                    groups[id] = defs;
                }
            }
        }
        else
        {
            foreach (var id in groupIds)
            {
                var defs = await source.ReadGroupAsync(root.Scope, id, ct);
                if (defs.IsDefault)
                    throw new StorageCorruptionException("Package lookup is missing object group metadata.");
                groups[id] = defs;
            }
        }

        var blobIdSet = new HashSet<ExtendedId>();
        foreach (var binding in fileBindings)
        {
            var group = groups[binding.GroupElement];
            if (binding.ObjectOrdinal < 0 || binding.ObjectOrdinal >= group.Length)
                throw new StorageCorruptionException("Resolved object ordinal is outside its group.");
            if (group[binding.ObjectOrdinal].BlobElement is { } blobId)
            {
                if (groups.ContainsKey(blobId))
                    throw new StorageCorruptionException("A package element cannot be both an object group and a BLOB.");
                blobIdSet.Add(blobId);
            }
        }

        var blobIds = blobIdSet.ToArray();
        StorageLimits.Check("graph elements", groupIds.Length + (long)blobIds.Length, limits.MaxGraphElements);
        var blobs = new Dictionary<ExtendedId, IndexedBlobMetadata>(blobIds.Length);
        foreach (var batch in blobIds.Chunk(256))
        {
            var returned = await source.ReadBlobMetadataAsync(root.Scope, batch, ct);
            if (returned.IsDefault || returned.Length != batch.Length)
                throw new StorageCorruptionException("Package lookup is missing BLOB metadata.");
            foreach (var meta in returned)
            {
                if (meta is null || meta.Scope != root.Scope || !blobs.TryAdd(meta.ElementId, meta))
                    throw new StorageCorruptionException("Package lookup returned duplicate or invalid BLOB metadata.");
            }
        }

        var handles = new Dictionary<ExtendedId, ContentHandle>(groupIds.Length + blobIds.Length);
        var seenKeys = new Dictionary<string, ContentHandle>(StringComparer.Ordinal);
        long totalGraphBytes = 0;
        await LoadElementHandlesAsync(groupIds, DataElementType.ObjectGroupDataElementData);
        await LoadElementHandlesAsync(blobIds, DataElementType.ObjectDataBLOBDataElementData);

        return BuildFileChunkMap(root, fileBindings, groups, handles, blobs, limits.MaxDocumentBytes, ct);

        async ValueTask LoadElementHandlesAsync(ExtendedId[] ids, DataElementType expectedType)
        {
            foreach (var batch in ids.Chunk(256))
            {
                ct.ThrowIfCancellationRequested();
                var requested = batch.ToHashSet();
                var descriptors = await source.ReadElementsAsync(root.Scope, batch, ct);
                if (descriptors.IsDefault || descriptors.Length != batch.Length)
                    throw new StorageCorruptionException("The package lookup did not return every requested element.");
                foreach (var descriptor in descriptors)
                {
                    if (descriptor is null || descriptor.Type != (uint)expectedType || !requested.Remove(descriptor.Id))
                        throw new StorageCorruptionException("The package lookup returned an unexpected element identity or type.");
                    var handle = descriptor.Payload;
                    if (handle?.Key is null || handle.Length < 0 || handle.Length > Array.MaxLength)
                        throw new StorageCorruptionException("Invalid package element handle.");
                    StorageLimits.Check("content read bytes", handle.Length, limits.MaxObjectBytes);
                    if (seenKeys.TryGetValue(handle.Key, out var previous) && previous != handle)
                        throw new StorageCorruptionException("Conflicting content handles share the same key.");
                    seenKeys[handle.Key] = handle;
                    totalGraphBytes = checked(totalGraphBytes + handle.Length);
                    StorageLimits.Check("graph bytes", totalGraphBytes, limits.MaxGraphBytes);
                    handles[descriptor.Id] = handle;
                }
            }
        }
    }

    /// <summary>
    /// Loads only object groups selected by the resolved file bindings and their BLOBs.
    /// The loader must verify each immutable physical payload against its recorded handle.
    /// </summary>
    public static ValueTask<ResolvedFileGraph> LoadFileAsync(DocumentPackageRoot root,
        IEnumerable<IndexedObjectBinding> bindings,
        Func<IndexedGraphScope, ExtendedId, CancellationToken, ValueTask<DataElement>> readElement,
        CancellationToken cancellationToken = default) =>
        LoadFileAsync(root, bindings, readElement, new ParsedFileElements(ownsBuffers: false), cancellationToken);

    // Save preparation owns its request and verified reads through reconstruction.
    // A public callback can reuse or mutate its buffers as soon as the next read starts.
    internal sealed class ParsedFileElements(bool ownsBuffers)
    {
        internal readonly Dictionary<ExtendedId, IReadOnlyList<ObjectGroupObjectView>> Groups = [];
        internal readonly Dictionary<ExtendedId, ReadOnlyMemory<byte>> Blobs = [];

        internal IReadOnlyList<ObjectGroupObjectView> ReadGroup(ExtendedId id, DataElement element)
        {
            if (!Groups.TryGetValue(id, out var group))
                Groups.Add(id, group = ObjectGroupDataElement.ParseOpaqueViews(element, detachContent: !ownsBuffers));
            return group;
        }

        internal ReadOnlyMemory<byte> ReadBlob(ExtendedId id, DataElement element)
        {
            if (!Blobs.TryGetValue(id, out var blob))
                Blobs.Add(id, blob = ownsBuffers ? IndexedGraphRecords.ReadBlobView(element) : IndexedGraphRecords.ReadBlob(element));
            return blob;
        }
    }

    internal static async ValueTask<ResolvedFileGraph> LoadFileAsync(DocumentPackageRoot root,
        IEnumerable<IndexedObjectBinding> bindings,
        Func<IndexedGraphScope, ExtendedId, CancellationToken, ValueTask<DataElement>> readElement,
        ParsedFileElements parsed, CancellationToken cancellationToken)
    {
        var objects = new List<ObjectGroupObjectView>();
        foreach (var binding in FileBindings(root, bindings))
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (!parsed.Groups.TryGetValue(binding.GroupElement, out var group))
            {
                var element = await readElement(root.Scope, binding.GroupElement, cancellationToken);
                CheckIdentity(element, binding.GroupElement, DataElementType.ObjectGroupDataElementData);
                group = parsed.ReadGroup(binding.GroupElement, element);
            }
            var obj = BoundObject(group, binding);
            if (obj.Declaration.BlobReference is { } blobId)
            {
                var id = Capture(blobId);
                if (!parsed.Blobs.TryGetValue(id, out var content))
                {
                    var blob = await readElement(root.Scope, id, cancellationToken);
                    CheckIdentity(blob, id, DataElementType.ObjectDataBLOBDataElementData);
                    content = parsed.ReadBlob(id, blob);
                }
                obj = obj with { Content = content };
            }
            objects.Add(obj);
        }
        return ResolvedFileGraph.FromVerifiedObjects(objects, Restore(root.RootObject), cancellationToken);
    }

    private static IEnumerable<IndexedObjectBinding> FileBindings(DocumentPackageRoot root, IEnumerable<IndexedObjectBinding> bindings) =>
        BindingMap(root.Scope, bindings).Values.Where(b => b.Key.Cell == root.Cell && b.Key.ObjectPartitionId == 1);

    private static ObjectGroupObjectView BoundObject(IReadOnlyList<ObjectGroupObjectView> group, IndexedObjectBinding binding)
    {
        if (binding.ObjectOrdinal >= group.Count)
            throw new StorageCorruptionException("Resolved object ordinal is outside its group.");
        var obj = group[binding.ObjectOrdinal];
        var declared = obj.Declaration;
        if (Capture(declared.ObjectGuid) != binding.Key.ObjectId || declared.PartitionId != binding.Key.ObjectPartitionId)
            throw new StorageCorruptionException("Resolved object binding disagrees with its immutable group.");
        return obj;
    }

    private static void CheckIdentity(DataElement element, ExtendedId id, DataElementType type)
    {
        if (Capture(element.DataElementExtendedGuid) != id || element.DataElementType != type)
            throw new StorageCorruptionException("Immutable element lookup returned the wrong identity or type.");
    }
}
