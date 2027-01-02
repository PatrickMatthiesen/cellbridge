using System.Buffers.Binary;
using System.Security.Cryptography;
using CellBridge.FssHttpB;
using CellBridge.Storage.Abstractions;
using static CellBridge.FssHttpB.GenericPartitionGraphSnapshot.DeferredBlobInfo;

namespace CellBridge.AspNetCore;

/// <summary>One revision of an online notebook file. The storage envelope is private to
/// CellBridge. Never return it as a standalone OneNote file.</summary>
internal static class OneNoteOnlinePackage
{
    private static ReadOnlySpan<byte> SignatureV1 => "CellBridge\0ONESTORE\x01"u8;
    private static ReadOnlySpan<byte> SignatureV2 => "CellBridge\0ONESTORE\x02"u8;
    private static ReadOnlySpan<byte> SignatureV3 => "CellBridge\0ONESTORE\x03"u8;
    private const int DirectoryHeaderLength = 20 + 4 + 4; // signature + metadataLength + blobCount

    internal static bool Matches(ReadOnlySpan<byte> file) =>
        file.StartsWith(SignatureV3) || file.StartsWith(SignatureV2) || file.StartsWith(SignatureV1);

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
        var blobItems = new List<(ExGuid Id, SerialNumber Serial, bool FromPrevious, long PrevOffset, int Length,
            byte[] Sha256, int FileDataOffset, byte[]? Literal)>();

        foreach (var element in candidate.OwnedElements)
        {
            if (element.DataElementType == DataElementType.ObjectDataBLOBDataElementData)
            {
                if (deferred.TryGetValue(element.DataElementExtendedGuid, out var info))
                {
                    blobItems.Add((info.Id, info.SerialNumber, true, info.PayloadOffset, info.PayloadLength,
                        info.Sha256, info.FileDataOffset, null));
                }
                else
                {
                    var data = element.Data ?? throw new InvalidDataException("Missing OneNote BLOB payload.");
                    blobItems.Add((element.DataElementExtendedGuid, element.SerialNumber, false, 0, data.Length,
                        SHA256.HashData(data), ReadFileDataOffset(element), data));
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

        // Each entry records its identity, envelope bounds, envelope digest and relative file data offset.
        var dirSizer = new BinaryWriterEx();
        foreach (var item in blobItems)
        {
            item.Id.Serialize(dirSizer);
            item.Serial.Serialize(dirSizer);
            dirSizer.WriteInt64(0);
            dirSizer.WriteInt32(item.Length);
            dirSizer.WriteBytes(item.Sha256);
            dirSizer.WriteInt32(item.FileDataOffset);
        }
        int metadataLength = checked(metaPrefixBytes.Length + dirSizer.Length);
        long blobCursor = checked((long)DirectoryHeaderLength + metadataLength);

        var headerAndMetadata = GC.AllocateUninitializedArray<byte>(checked(DirectoryHeaderLength + metadataLength));
        SignatureV3.CopyTo(headerAndMetadata);
        BinaryPrimitives.WriteInt32LittleEndian(headerAndMetadata.AsSpan(20), metadataLength);
        BinaryPrimitives.WriteInt32LittleEndian(headerAndMetadata.AsSpan(24), blobItems.Count);
        metaPrefixBytes.CopyTo(headerAndMetadata, DirectoryHeaderLength);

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
            dirWriter.WriteInt32(item.FileDataOffset);
            segments[i] = item.FromPrevious
                ? new(true, item.PrevOffset, item.Length, default)
                : new(false, 0, item.Length, item.Literal!);
            blobCursor = checked(blobCursor + item.Length);
        }
        var dirBytes = dirWriter.ToArray();
        if (dirBytes.Length != dirSizer.Length)
            throw new InvalidOperationException("OneNote BLOB directory length mismatch.");
        dirBytes.CopyTo(headerAndMetadata, DirectoryHeaderLength + metaPrefixBytes.Length);
        return new DeltaPlan(headerAndMetadata, segments, blobCursor);
    }

    private static int ReadFileDataOffset(DataElement element)
    {
        try
        {
            var (bodyOffset, body) = IndexedGraphRecords.ReadBlobSlice(element);
            return Compact64bitInt.TryDecode(body.Span, out ulong length, out int prefix) && length == (ulong)(body.Length - prefix)
                ? checked(bodyOffset + prefix)
                : NotFileDataOffset;
        }
        catch (EndOfStreamException ex)
        {
            throw new InvalidDataException("Incomplete OneNote BLOB envelope.", ex);
        }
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

    /// <summary>Reads only the metadata section and BLOB directory of a OneNote package with a directory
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
        int fileDataOffset = ReadFileDataOffset(element);
        if (info.FileDataOffset != UnknownFileDataOffset && fileDataOffset != info.FileDataOffset)
            throw new StorageCorruptionException("OneNote BLOB file data offset disagrees with its directory entry.");
        return element;
    }

    private static async ValueTask<(OneNoteOnlineStore Store, int[] Boundaries)> ReadCoreAsync(
        Stream input, string extension, StorageLimits limits, bool loadBlobs, CancellationToken ct)
    {
        StorageLimits.Check("online notebook bytes", input.Length, Math.Min(limits.MaxDocumentBytes, Array.MaxLength));
        if (input.Length <= SignatureV1.Length || extension is not (".one" or ".onetoc2"))
            throw new InvalidDataException("Expected an online OneNote section or table of contents.");

        input.Position = 0;
        var probe = new byte[Math.Min((int)input.Length, DirectoryHeaderLength)];
        await input.ReadExactlyAsync(probe, ct);

        bool hasFileDataOffsets = probe.AsSpan().StartsWith(SignatureV3);
        if (hasFileDataOffsets || probe.AsSpan().StartsWith(SignatureV2))
            return await ReadWithDirectoryAsync(input, probe, extension, limits, loadBlobs, hasFileDataOffsets, ct);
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

    private static async ValueTask<(OneNoteOnlineStore Store, int[] Boundaries)> ReadWithDirectoryAsync(
        Stream input, byte[] header, string extension, StorageLimits limits, bool loadBlobs, bool hasFileDataOffsets,
        CancellationToken ct)
    {
        if (header.Length < DirectoryHeaderLength)
            throw new InvalidDataException("Incomplete OneNote package header.");
        int metadataLength = BinaryPrimitives.ReadInt32LittleEndian(header.AsSpan(20));
        int blobCount = BinaryPrimitives.ReadInt32LittleEndian(header.AsSpan(24));
        if (metadataLength <= 0 || blobCount < 0 || blobCount > limits.MaxGraphElements ||
            (long)DirectoryHeaderLength + metadataLength > input.Length)
            throw new InvalidDataException("Invalid OneNote package bounds.");

        var metaBytes = GC.AllocateUninitializedArray<byte>(metadataLength);
        await input.ReadExactlyAsync(metaBytes, ct);
        try
        {
            var reader = new BinaryReaderEx(metaBytes);
            var index = ExGuid.Deserialize(reader);
            var package = DataElementPackage.Deserialize(reader);
            if (package.DataElements.Any(e => e.DataElementType == DataElementType.ObjectDataBLOBDataElementData))
                throw new InvalidDataException("OneNote metadata section cannot contain inline BLOB elements.");

            long expectedOffset = (long)DirectoryHeaderLength + metadataLength;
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
                int fileDataOffset = hasFileDataOffsets ? reader.ReadInt32() : UnknownFileDataOffset;
                if (id.IsNull || offset != expectedOffset || length < 0 || length > input.Length - offset ||
                    fileDataOffset < NotFileDataOffset || fileDataOffset > length)
                    throw new InvalidDataException("Invalid OneNote BLOB directory entry.");
                var info = new GenericPartitionGraphSnapshot.DeferredBlobInfo(id, serial, offset, length, sha, fileDataOffset);
                if (!deferred.TryAdd(id, info))
                    throw new InvalidDataException("Duplicate OneNote BLOB directory entry.");
                expectedOffset = checked(offset + length);
                if (expectedOffset <= int.MaxValue && expectedOffset < input.Length)
                    boundaries.Add((int)expectedOffset);
            }
            if (reader.Remaining != 0 || expectedOffset != input.Length)
                throw new InvalidDataException("Unexpected or missing data in OneNote package.");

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
                        throw new InvalidDataException("OneNote BLOB payload disagrees with its directory digest.");
                    var element = new DataElement(DataElementType.ObjectDataBLOBDataElementData, info.Id, info.SerialNumber)
                        { Data = blobData };
                    if (info.FileDataOffset != UnknownFileDataOffset && ReadFileDataOffset(element) != info.FileDataOffset)
                        throw new InvalidDataException("OneNote BLOB file data offset disagrees with its directory entry.");
                    allElements.Add(element);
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
