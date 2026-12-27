using System.Security.Cryptography;

namespace CellBridge.FssHttpB;

/// <summary>Builds the root, leaf and byte objects used by Word's file stream.</summary>
public static class FileContentPartitionBuilder
{
    public static FsshttpbResponse BuildQueryChangesResponse(ulong requestId, byte[] content,
        StorageManifestBuilder.StableIdentity identity, ulong knowledgeSequence)
    {
        ArgumentNullException.ThrowIfNull(content);
        var root = identity.ObjectGuid;
        var leaf = new ExGuid(root.Value ^ 0x80000000U, root.Guid);
        var bytes = new ExGuid(root.Value ^ 0x40000000U, root.Guid);
        var nodes = FsshttpdNodeSerializer.SerializeLegacyFile(content);
        var group = FileObjectGroupSerializer.Serialize(
        [
            new(root, nodes.Root, [leaf]),
            new(leaf, nodes.Leaf, [bytes]),
            new(bytes, content, []),
        ]);
        return StorageManifestBuilder.BuildResponse(requestId, identity, knowledgeSequence, group);
    }

    /// <summary>
    /// Builds a ZIP-aware chunked file graph when the content spans multiple chunks
    /// or has large aligned ZIP records, and falls back to the compact single-group
    /// representation for small files.
    /// </summary>
    internal static FsshttpbResponse BuildChunkedQueryChangesResponse(ulong requestId, byte[] content,
        StorageManifestBuilder.StableIdentity identity, ulong knowledgeSequence,
        int maxChunkSize = FsshttpdChunker.DefaultChunkSize,
        int minAlignedRecordSize = ZipChunking.DefaultMinAlignedRecordSize)
    {
        ArgumentNullException.ThrowIfNull(content);
        var planned = ZipChunking.PlanChunks(content, maxChunkSize, minAlignedRecordSize);
        if (planned.Count <= 1)
            return BuildQueryChangesResponse(requestId, content, identity, knowledgeSequence);

        var groups = new List<DataElement>(planned.Count);
        var seen = new HashSet<ExGuid>();
        var leaves = new List<ExGuid>(planned.Count);
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        foreach (var (offset, length) in planned)
        {
            var bytes = content.AsMemory(offset, length);
            var chunk = IdentifyChunk(hash, bytes.Span);
            leaves.Add(chunk.Leaf);
            if (seen.Add(chunk.Group))
                groups.Add(chunk.CreateGroup(bytes, new(identity.SerialGuid, 5UL + (ulong)groups.Count)));
        }

        var root = FileObjectGroupSerializer.Serialize(
        [
            new(identity.ObjectGuid, FsshttpdNodeSerializer.SerializeSimpleRoot((ulong)content.LongLength), leaves),
        ]);
        return StorageManifestBuilder.BuildResponse(requestId, identity, knowledgeSequence, root, groups);
    }

    // Initial imports and client saves must frame identical chunks identically.
    internal static ChunkIdentity IdentifyChunk(IncrementalHash hash, ReadOnlySpan<byte> bytes)
    {
        Span<byte> digest = stackalloc byte[SHA256.HashSizeInBytes];
        hash.AppendData("CellBridge client chunk v1"u8);
        hash.AppendData(bytes);
        hash.GetHashAndReset(digest);
        return new(new Guid(digest[..16]));
    }

    internal readonly record struct ChunkIdentity(Guid Id)
    {
        internal ExGuid Group => new(1, Id);
        internal ExGuid Leaf => new(2, Id);

        internal DataElement CreateGroup(ReadOnlyMemory<byte> chunk, SerialNumber serial)
        {
            var bytes = new ExGuid(3, Id);
            var leaf = FsshttpdNodeSerializer.SerializeSimpleLeaf((ulong)chunk.Length, SHA1.HashData(chunk.Span));
            return new(DataElementType.ObjectGroupDataElementData, Group, serial)
            {
                Data = FileObjectGroupSerializer.Serialize([new(Leaf, leaf, [bytes]), new(bytes, chunk, [])]),
            };
        }
    }
}
