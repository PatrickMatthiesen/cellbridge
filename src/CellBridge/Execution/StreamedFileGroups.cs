using System.Buffers;
using System.Security.Cryptography;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>Stages bounded batches of immutable chunk groups. Only descriptors survive each batch.</summary>
internal sealed class StreamedFileGroups(IndexedGraphScope scope, IContentStore content,
    StorageLimits limits, Stream source, bool creating)
{
    private const int BatchSize = 16;
    private readonly List<PreparedContent> pending = new(BatchSize);
    private long bytes;
    private FileChunkMap? verified;
    internal List<IndexedElementMetadata> Records { get; } = [];
    internal List<GraphElementState> Elements { get; } = [];

    internal async ValueTask AddAsync(DataElement element, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (element.DataElementType != DataElementType.ObjectGroupDataElementData || element.Data is null)
            throw new InvalidDataException("A file chunk must be an object group.");
        StorageLimits.Check("graph object bytes", element.Data.Length, limits.MaxObjectBytes);
        StorageLimits.Check("graph elements", Elements.Count + 1L, limits.MaxGraphElements);
        bytes = checked(bytes + element.Data.Length);
        StorageLimits.Check("graph bytes", bytes, limits.MaxGraphBytes);
        var payload = new PreparedContent(element.Data);
        var id = IndexedDocumentGraph.Capture(element.DataElementExtendedGuid);
        Records.Add(IndexedDocumentGraph.ReadMetadata(scope, element));
        Elements.Add(new(id, (uint)element.DataElementType,
            new(element.SerialNumber.Guid, element.SerialNumber.Value), payload.Handle) { MappingSerials = [] });
        if (!creating) return;
        pending.Add(payload);
        if (pending.Count == BatchSize) await FlushAsync(ct);
    }

    internal async ValueTask FlushAsync(CancellationToken ct)
    {
        if (pending.Count == 0) return;
        var start = Elements.Count - pending.Count;
        var handles = await content.WritePreparedCreateAsync(pending.ToArray(), ct);
        for (int i = 0; i < handles.Count; i++)
            Elements[start + i] = Elements[start + i] with { Payload = handles[i] };
        pending.Clear();
    }

    // Do not reserve document bytes until the entire candidate passes the graph,
    // receipt, history and delivery checks. Only re-read genuinely new groups.
    internal async ValueTask StageChangesAsync(IReadOnlyCollection<GraphElementState> newChunks, CancellationToken ct)
    {
        var map = verified ?? throw new InvalidOperationException("Verify the file before staging its changes.");
        if (newChunks.Count == 0) return;
        var needed = newChunks.ToDictionary(group => group.Id);
        var bytes = ArrayPool<byte>.Shared.Rent(FsshttpdChunker.DefaultChunkSize);
        try
        {
            foreach (var slice in map.Slices)
            {
                ct.ThrowIfCancellationRequested();
                if (!needed.Remove(slice.DataGroupElement, out var group)) continue;
                source.Position = slice.StartOffset;
                var block = bytes.AsMemory(0, slice.Length);
                await source.ReadExactlyAsync(block, ct);
                var identity = new FileContentPartitionBuilder.ChunkIdentity(group.Id.Guid);
                var data = identity.CreateGroup(block, new(group.Serial.Guid, group.Serial.Value));
                var payload = new PreparedContent(data.Data!);
                if (payload.Handle != group.Payload)
                    throw new StorageCorruptionException("The staged file changed after validation.");
                pending.Add(payload);
                if (pending.Count == BatchSize)
                {
                    await content.WritePreparedAsync(pending.ToArray(), ct);
                    pending.Clear();
                }
            }
            if (needed.Count != 0)
                throw new StorageCorruptionException("A staged group is absent from the resolved file.");
            if (pending.Count != 0) await content.WritePreparedAsync(pending.ToArray(), ct);
            pending.Clear();
        }
        finally { ArrayPool<byte>.Shared.Return(bytes, clearArray: true); }
    }

    // Verify the resolved graph in order against the private, validated spool. Reading
    // the content store here would issue a second remote read for every payload.
    internal async ValueTask VerifyAsync(FileChunkMap map, string expectedSha256, CancellationToken ct)
    {
        if (source.Length != map.TotalLength)
            throw new StorageCorruptionException("The file graph disagrees with the staged file length.");
        source.Position = 0;
        using var flat = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        using var leaf = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        var buffer = ArrayPool<byte>.Shared.Rent(64 * 1024);
        try
        {
            foreach (var slice in map.Slices)
            {
                ct.ThrowIfCancellationRequested();
                if (source.Position != slice.StartOffset)
                    throw new StorageCorruptionException("The file graph contains a gap or overlap.");
                for (int remaining = slice.Length; remaining > 0;)
                {
                    int take = Math.Min(remaining, buffer.Length);
                    await source.ReadExactlyAsync(buffer.AsMemory(0, take), ct);
                    flat.AppendData(buffer, 0, take);
                    leaf.AppendData(buffer, 0, take);
                    remaining -= take;
                }
                if (Convert.ToHexStringLower(leaf.GetHashAndReset()) != slice.DataSha256)
                    throw new StorageCorruptionException("A resolved chunk disagrees with the staged file.");
            }
            if (source.Position != source.Length || Convert.ToHexStringLower(flat.GetHashAndReset()) != expectedSha256)
                throw new StorageCorruptionException("The resolved graph disagrees with the staged file.");
            verified = map;
        }
        finally { ArrayPool<byte>.Shared.Return(buffer, clearArray: true); }
    }
}
