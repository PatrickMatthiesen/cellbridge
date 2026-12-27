using System.Security.Cryptography;
using CellBridge.FssHttpB;

namespace CellBridge.Storage.Abstractions;

public static partial class IndexedDocumentGraph
{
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

    // Parse each group once and retain only the selected objects, including their BLOB references.
    internal static async ValueTask<ResolvedFileGraph> LoadPackageFileAsync(DocumentPackageRoot root,
        IEnumerable<IndexedObjectBinding> bindings, IIndexedSaveSource source, IContentStore content,
        StorageLimits limits, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        var groups = FileBindings(root, bindings).ToLookup(binding => binding.GroupElement);
        var reader = new PackageElementReader(root.Scope, source, content, limits);
        var objects = new List<ObjectGroupObjectView>();
        var blobs = new Dictionary<ExtendedId, List<int>>();
        await reader.ReadAsync(groups.Select(group => group.Key), DataElementType.ObjectGroupDataElementData, (id, element) =>
        {
            var group = ObjectGroupDataElement.ParseOpaqueViews(element);
            foreach (var binding in groups[id])
            {
                ct.ThrowIfCancellationRequested();
                var obj = BoundObject(group, binding);
                if (obj.Declaration.BlobReference is { } reference)
                {
                    var blob = Capture(reference);
                    if (groups.Contains(blob))
                        throw new StorageCorruptionException("A package element cannot be both an object group and a BLOB.");
                    if (!blobs.TryGetValue(blob, out var positions)) blobs.Add(blob, positions = []);
                    positions.Add(objects.Count);
                }
                objects.Add(obj);
            }
        }, ct);

        await reader.ReadAsync(blobs.Keys, DataElementType.ObjectDataBLOBDataElementData, (id, element) =>
        {
            var bytes = IndexedGraphRecords.ReadBlobView(element);
            foreach (var position in blobs[id])
                objects[position] = objects[position] with { Content = bytes };
        }, ct);
        return ResolvedFileGraph.FromVerifiedObjects(objects, Restore(root.RootObject), ct);
    }

    private sealed class PackageElementReader(IndexedGraphScope scope, IIndexedSaveSource source, IContentStore content,
        StorageLimits limits)
    {
        private readonly Dictionary<string, ContentHandle> handles = new(StringComparer.Ordinal);
        private long bytes;
        private int count;

        internal async ValueTask ReadAsync(IEnumerable<ExtendedId> ids, DataElementType type,
            Action<ExtendedId, DataElement> consume, CancellationToken ct)
        {
            foreach (var batch in ids.Chunk(64))
            {
                ct.ThrowIfCancellationRequested();
                count += batch.Length;
                StorageLimits.Check("graph elements", count, limits.MaxGraphElements);
                var requested = batch.ToHashSet();
                var descriptors = await source.ReadElementsAsync(scope, batch, ct);
                ct.ThrowIfCancellationRequested();
                if (descriptors.IsDefault || descriptors.Length != batch.Length)
                    throw new StorageCorruptionException("The package lookup did not return every requested element.");
                foreach (var descriptor in descriptors)
                {
                    if (descriptor is null || descriptor.Type != (uint)type || !requested.Remove(descriptor.Id))
                        throw new StorageCorruptionException("The package lookup returned an unexpected element identity or type.");
                    var handle = descriptor.Payload;
                    if (handle?.Key is null || handle.Length < 0 || handle.Length > Array.MaxLength)
                        throw new StorageCorruptionException("Invalid package element handle.");
                    StorageLimits.Check("content read bytes", handle.Length, limits.MaxObjectBytes);
                    if (handles.TryGetValue(handle.Key, out var previous) && previous != handle)
                        throw new StorageCorruptionException("Conflicting content handles share the same key.");
                    handles[handle.Key] = handle;
                    bytes += handle.Length;
                    StorageLimits.Check("graph bytes", bytes, limits.MaxGraphBytes);
                }

                // Keep each physical read within 1 MiB, except for indivisible larger objects.
                for (int offset = 0; offset < descriptors.Length;)
                {
                    int end = offset;
                    long remaining = 1024 * 1024;
                    while (end < descriptors.Length && (end == offset || descriptors[end].Payload.Length <= remaining))
                        remaining -= descriptors[end++].Payload.Length;
                    var items = descriptors.AsSpan(offset, end - offset).ToArray();
                    var payloads = await content.ReadManyVerifiedAsync(items.Select(item => item.Payload), limits.MaxObjectBytes, ct);
                    foreach (var item in items)
                    {
                        ct.ThrowIfCancellationRequested();
                        consume(item.Id, new DataElement(type, Restore(item.Id), new(item.Serial.Guid, item.Serial.Value))
                            { Data = payloads[item.Payload.Key] });
                    }
                    offset = end;
                }
            }
        }
    }

    // Hash the resolved chunks once. A whole-file upload already has a validated
    // scratch file and only needs the reconstructed graph's length and digest.
    internal static async ValueTask<(long Length, string Sha256)> WritePackageAsync(ResolvedFileGraph file, Stream? scratch,
        long maxDocumentBytes, CancellationToken cancellationToken)
    {
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        using var destination = new HashingWriteStream(scratch ?? Stream.Null, hash);
        var length = await file.MaterializeToAsync(destination, maxDocumentBytes, cancellationToken);
        if (scratch is not null)
        {
            await scratch.FlushAsync(cancellationToken);
            if (scratch.Length != length)
                throw new StorageCorruptionException("Reconstructed package length disagrees with the scratch file.");
            scratch.Position = 0;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return (length, Convert.ToHexStringLower(hash.GetHashAndReset()));
    }

    private sealed class HashingWriteStream(Stream destination, IncrementalHash hash) : Stream
    {
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() => destination.Flush();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count)
        {
            hash.AppendData(buffer, offset, count);
            destination.Write(buffer, offset, count);
        }
        public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            hash.AppendData(buffer.Span);
            return destination.WriteAsync(buffer, cancellationToken);
        }
    }

    private static void CheckIdentity(DataElement element, ExtendedId id, DataElementType type)
    {
        if (Capture(element.DataElementExtendedGuid) != id || element.DataElementType != type)
            throw new StorageCorruptionException("Immutable element lookup returned the wrong identity or type.");
    }
}
