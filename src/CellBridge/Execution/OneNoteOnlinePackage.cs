using System.Buffers.Binary;
using System.Security.Cryptography;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

/// <summary>One revision of an online notebook file. The storage envelope is private to
/// CellBridge. Never return it as a standalone OneNote file.</summary>
internal static class OneNoteOnlinePackage
{
    private static ReadOnlySpan<byte> SignatureV1 => "CellBridge\0ONESTORE\x01"u8;
    private static ReadOnlySpan<byte> SignatureV2 => "CellBridge\0ONESTORE\x02"u8;
    private const int V2HeaderLength = 20 + 4 + 4; // signature + metadataLength + blobCount

    internal static bool Matches(ReadOnlySpan<byte> file) =>
        file.StartsWith(SignatureV2) || file.StartsWith(SignatureV1);

    internal readonly record struct BlobSegment(bool FromPrevious, long PreviousOffset, int Length, ReadOnlyMemory<byte> Literal);

    internal sealed record DeltaPlan(byte[] HeaderAndMetadata, BlobSegment[] Blobs, long TotalLength);

    internal static byte[] Encode(GenericPartitionGraphSnapshot graph)
    {
        var plan = PlanDelta(graph);
        var output = GC.AllocateUninitializedArray<byte>(checked((int)plan.TotalLength));
        plan.HeaderAndMetadata.CopyTo(output, 0);
        int cursor = plan.HeaderAndMetadata.Length;
        foreach (var blob in plan.Blobs)
        {
            if (blob.FromPrevious) throw new InvalidOperationException("Encoding requires a complete OneNote graph.");
            blob.Literal.Span.CopyTo(output.AsSpan(cursor));
            cursor += blob.Length;
        }
        return output;
    }

    internal static DeltaPlan PlanDelta(GenericPartitionGraphSnapshot candidate)
    {
        var deferred = candidate.DeferredBlobs;
        var metaElements = new List<DataElement>();
        var blobItems = new List<(ExGuid Id, SerialNumber Serial, bool FromPrevious, long PrevOffset, int Length, byte[] Sha256, byte[]? Literal)>();

        foreach (var element in candidate.OwnedElements)
        {
            if (element.DataElementType == DataElementType.ObjectDataBLOBDataElementData)
            {
                if (deferred.TryGetValue(element.DataElementExtendedGuid, out var info))
                {
                    blobItems.Add((info.Id, info.SerialNumber, true, info.PayloadOffset, info.PayloadLength, info.Sha256, null));
                }
                else
                {
                    var data = element.Data ?? throw new InvalidDataException("Missing OneNote BLOB payload.");
                    blobItems.Add((element.DataElementExtendedGuid, element.SerialNumber, false, 0, data.Length,
                        SHA256.HashData(data), data));
                }
            }
            else
            {
                metaElements.Add(element);
            }
        }
        blobItems.Sort((a, b) =>
        {
            int cmp = a.Id.Guid.CompareTo(b.Id.Guid);
            return cmp != 0 ? cmp : a.Id.Value.CompareTo(b.Id.Value);
        });

        // Serialize metadata + blob directory; compute final payload offsets in two passes
        // (first pass measures MetadataLength, second pass writes exact PayloadOffsets).
        var metaPrefix = new BinaryWriterEx();
        candidate.StorageIndex.Serialize(metaPrefix);
        new DataElementPackage { DataElements = metaElements }.Serialize(metaPrefix);
        var metaPrefixBytes = metaPrefix.ToArray();

        // Measure directory length: each entry has ExGuid + SerialNumber + int64 offset + int32 length + 32-byte sha256.
        var dirSizer = new BinaryWriterEx();
        foreach (var item in blobItems)
        {
            item.Id.Serialize(dirSizer);
            item.Serial.Serialize(dirSizer);
            dirSizer.WriteInt64(0);
            dirSizer.WriteInt32(item.Length);
            dirSizer.WriteBytes(item.Sha256);
        }
        int metadataLength = checked(metaPrefixBytes.Length + dirSizer.Length);
        long blobCursor = checked((long)V2HeaderLength + metadataLength);

        var headerAndMetadata = GC.AllocateUninitializedArray<byte>(checked(V2HeaderLength + metadataLength));
        SignatureV2.CopyTo(headerAndMetadata);
        BinaryPrimitives.WriteInt32LittleEndian(headerAndMetadata.AsSpan(20), metadataLength);
        BinaryPrimitives.WriteInt32LittleEndian(headerAndMetadata.AsSpan(24), blobItems.Count);
        metaPrefixBytes.CopyTo(headerAndMetadata, V2HeaderLength);

        var dirWriter = new BinaryWriterEx();
        var segments = new BlobSegment[blobItems.Count];
        for (int i = 0; i < blobItems.Count; i++)
        {
            var item = blobItems[i];
            item.Id.Serialize(dirWriter);
            item.Serial.Serialize(dirWriter);
            dirWriter.WriteInt64(blobCursor);
            dirWriter.WriteInt32(item.Length);
            dirWriter.WriteBytes(item.Sha256);
            segments[i] = item.FromPrevious
                ? new(true, item.PrevOffset, item.Length, default)
                : new(false, 0, item.Length, item.Literal!);
            blobCursor = checked(blobCursor + item.Length);
        }
        var dirBytes = dirWriter.ToArray();
        if (dirBytes.Length != dirSizer.Length)
            throw new InvalidOperationException("OneNote BLOB directory length mismatch.");
        dirBytes.CopyTo(headerAndMetadata, V2HeaderLength + metaPrefixBytes.Length);
        return new DeltaPlan(headerAndMetadata, segments, blobCursor);
    }

    internal static async ValueTask<(OneNoteOnlineStore Store, int[] ChunkBoundaries)> ReadWithBoundariesAsync(
        Stream input, string extension, StorageLimits limits, CancellationToken ct)
    {
        var (store, boundaries) = await ReadCoreAsync(input, extension, limits, loadBlobs: true, ct);
        return (store, boundaries);
    }

    internal static async ValueTask<OneNoteOnlineStore> ReadAsync(Stream input, string extension, StorageLimits limits,
        CancellationToken ct)
    {
        var (store, _) = await ReadCoreAsync(input, extension, limits, loadBlobs: true, ct);
        return store;
    }

    /// <summary>Reads only the metadata section and BLOB directory of a v2 OneNote package
    /// without fetching untouched attachment BLOBs from <see cref="ChunkMapStream"/>.</summary>
    internal static async ValueTask<OneNoteOnlineStore> ReadMetadataAsync(Stream input, string extension,
        StorageLimits limits, CancellationToken ct)
    {
        var (store, _) = await ReadCoreAsync(input, extension, limits, loadBlobs: false, ct);
        return store;
    }

    internal static async ValueTask<DataElement> ReadBlobAsync(Stream input,
        GenericPartitionGraphSnapshot.DeferredBlobInfo info, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        var bytes = GC.AllocateUninitializedArray<byte>(info.PayloadLength);
        input.Position = info.PayloadOffset;
        await input.ReadExactlyAsync(bytes, ct);
        if (!SHA256.HashData(bytes).AsSpan().SequenceEqual(info.Sha256))
            throw new StorageCorruptionException("OneNote attachment BLOB content disagrees with its recorded digest.");
        var element = new DataElement(DataElementType.ObjectDataBLOBDataElementData, info.Id, info.SerialNumber) { Data = bytes };
        _ = IndexedGraphRecords.ReadBlobView(element);
        return element;
    }

    private static async ValueTask<(OneNoteOnlineStore Store, int[] Boundaries)> ReadCoreAsync(
        Stream input, string extension, StorageLimits limits, bool loadBlobs, CancellationToken ct)
    {
        StorageLimits.Check("online notebook bytes", input.Length, Math.Min(limits.MaxDocumentBytes, Array.MaxLength));
        if (input.Length <= SignatureV1.Length || extension is not (".one" or ".onetoc2"))
            throw new InvalidDataException("Expected an online OneNote section or table of contents.");

        input.Position = 0;
        var probe = new byte[Math.Min((int)input.Length, V2HeaderLength)];
        await input.ReadExactlyAsync(probe, ct);

        if (probe.AsSpan().StartsWith(SignatureV2))
            return await ReadV2Async(input, probe, extension, limits, loadBlobs, ct);
        if (!probe.AsSpan().StartsWith(SignatureV1))
            throw new InvalidDataException("Invalid OneNote online package.");

        // Legacy v1 envelope: full sequential read.
        var bytes = GC.AllocateUninitializedArray<byte>((int)input.Length);
        probe.CopyTo(bytes, 0);
        if (bytes.Length > probe.Length)
            await input.ReadExactlyAsync(bytes.AsMemory(probe.Length), ct);
        try
        {
            var reader = new BinaryReaderEx(bytes.AsMemory(SignatureV1.Length));
            var index = ExGuid.Deserialize(reader);
            var package = DataElementPackage.Deserialize(reader);
            if (reader.Remaining != 0) throw new InvalidDataException("Unexpected data following the OneNote package.");
            var graph = GenericPartitionGraphSnapshot.CreateOnlineOwned(package.DataElements, index, limits.GraphTraversalLimits());
            var result = OneNoteOnlineStore.Read(graph, OneNoteOnlineReadProfile.OneDrive);
            if ((extension == ".one") != (result.Kind == OneNoteOnlineKind.Section))
                throw new InvalidDataException("The graph schema does not match the OneNote file extension.");
            return (result, []);
        }
        catch (EndOfStreamException e) { throw new InvalidDataException("Incomplete OneNote package.", e); }
    }

    private static async ValueTask<(OneNoteOnlineStore Store, int[] Boundaries)> ReadV2Async(
        Stream input, byte[] header, string extension, StorageLimits limits, bool loadBlobs, CancellationToken ct)
    {
        if (header.Length < V2HeaderLength)
            throw new InvalidDataException("Incomplete OneNote v2 package header.");
        int metadataLength = BinaryPrimitives.ReadInt32LittleEndian(header.AsSpan(20));
        int blobCount = BinaryPrimitives.ReadInt32LittleEndian(header.AsSpan(24));
        if (metadataLength <= 0 || blobCount < 0 || blobCount > limits.MaxGraphElements ||
            (long)V2HeaderLength + metadataLength > input.Length)
            throw new InvalidDataException("Invalid OneNote v2 package bounds.");

        var metaBytes = GC.AllocateUninitializedArray<byte>(metadataLength);
        await input.ReadExactlyAsync(metaBytes, ct);
        try
        {
            var reader = new BinaryReaderEx(metaBytes);
            var index = ExGuid.Deserialize(reader);
            var package = DataElementPackage.Deserialize(reader);
            if (package.DataElements.Any(e => e.DataElementType == DataElementType.ObjectDataBLOBDataElementData))
                throw new InvalidDataException("OneNote v2 metadata section cannot contain inline BLOB elements.");

            long expectedOffset = (long)V2HeaderLength + metadataLength;
            var deferred = new Dictionary<ExGuid, GenericPartitionGraphSnapshot.DeferredBlobInfo>(blobCount);
            var boundaries = new List<int>(blobCount + 1);
            if (blobCount > 0 && expectedOffset <= int.MaxValue)
                boundaries.Add((int)expectedOffset);
            for (int i = 0; i < blobCount; i++)
            {
                ct.ThrowIfCancellationRequested();
                var id = ExGuid.Deserialize(reader);
                var serial = SerialNumber.Deserialize(reader);
                long offset = reader.ReadInt64();
                int length = reader.ReadInt32();
                var sha = reader.ReadBytes(SHA256.HashSizeInBytes);
                if (id.IsNull || offset != expectedOffset || length < 0 || length > input.Length - offset)
                    throw new InvalidDataException("Invalid OneNote v2 BLOB directory entry.");
                var info = new GenericPartitionGraphSnapshot.DeferredBlobInfo(id, serial, offset, length, sha);
                if (!deferred.TryAdd(id, info))
                    throw new InvalidDataException("Duplicate OneNote v2 BLOB directory entry.");
                expectedOffset = checked(offset + length);
                if (expectedOffset <= int.MaxValue && expectedOffset < input.Length)
                    boundaries.Add((int)expectedOffset);
            }
            if (reader.Remaining != 0 || expectedOffset != input.Length)
                throw new InvalidDataException("Unexpected or missing data in OneNote v2 package.");

            GenericPartitionGraphSnapshot graph;
            if (!loadBlobs || blobCount == 0)
            {
                graph = GenericPartitionGraphSnapshot.CreateOnlineOwned(
                    package.DataElements, index, limits.GraphTraversalLimits(), deferred);
            }
            else
            {
                var allElements = new List<DataElement>(package.DataElements.Count + blobCount);
                allElements.AddRange(package.DataElements);
                var actualHash = new byte[SHA256.HashSizeInBytes];
                foreach (var info in deferred.Values)
                {
                    ct.ThrowIfCancellationRequested();
                    var blobData = GC.AllocateUninitializedArray<byte>(info.PayloadLength);
                    await input.ReadExactlyAsync(blobData, ct);
                    SHA256.HashData(blobData, actualHash);
                    if (!actualHash.AsSpan().SequenceEqual(info.Sha256))
                        throw new InvalidDataException("OneNote v2 BLOB payload disagrees with its directory digest.");
                    var blob = new DataElement(DataElementType.ObjectDataBLOBDataElementData, info.Id, info.SerialNumber)
                        { Data = blobData };
                    // Unscoped queries can also return BLOBs outside the current cell closure.
                    _ = IndexedGraphRecords.ReadBlobView(blob);
                    allElements.Add(blob);
                }
                graph = GenericPartitionGraphSnapshot.CreateOnlineOwned(allElements, index, limits.GraphTraversalLimits());
            }

            var result = OneNoteOnlineStore.Read(graph, OneNoteOnlineReadProfile.OneDrive);
            if ((extension == ".one") != (result.Kind == OneNoteOnlineKind.Section))
                throw new InvalidDataException("The graph schema does not match the OneNote file extension.");
            return (result, boundaries.ToArray());
        }
        catch (EndOfStreamException e) { throw new InvalidDataException("Incomplete OneNote package.", e); }
    }
}
