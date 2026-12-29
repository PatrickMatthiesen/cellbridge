using System.Buffers;
using System.Security.Cryptography;

namespace CellBridge.FssHttpB;

/// <summary>Builds the root, leaf and byte objects used by Word's file stream.</summary>
public static class FileContentPartitionBuilder
{
    public static FsshttpbResponse BuildQueryChangesResponse(ulong requestId, byte[] content,
        StorageManifestBuilder.StableIdentity identity, ulong knowledgeSequence)
    {
        ArgumentNullException.ThrowIfNull(content);
        return BuildLegacyResponse(requestId, content, identity, knowledgeSequence);
    }

    private static FsshttpbResponse BuildLegacyResponse(ulong requestId, ReadOnlyMemory<byte> content,
        StorageManifestBuilder.StableIdentity identity, ulong knowledgeSequence)
    {
        var root = identity.ObjectGuid;
        var leaf = new ExGuid(root.Value ^ 0x80000000U, root.Guid);
        var bytes = new ExGuid(root.Value ^ 0x40000000U, root.Guid);
        var nodes = FsshttpdNodeSerializer.SerializeLegacyFile(content.Span);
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
        int minAlignedRecordSize = ZipChunking.DefaultMinAlignedRecordSize, IReadOnlyList<int>? validatedBoundaries = null)
    {
        ArgumentNullException.ThrowIfNull(content);
        var planned = validatedBoundaries is null
            ? ZipChunking.PlanChunks(content, maxChunkSize, minAlignedRecordSize)
            : ZipChunking.PlanChunks(content.Length, validatedBoundaries, maxChunkSize);
        if (planned.Count <= 1)
            return BuildQueryChangesResponse(requestId, content, identity, knowledgeSequence);

        using var graph = new ChunkedFileGraph(identity, planned.Count);
        foreach (var (offset, length) in planned)
            graph.Add(content.AsMemory(offset, length));
        return graph.BuildResponse(requestId, knowledgeSequence, content.LongLength);
    }

    /// <summary>
    /// Awaits storage of each distinct chunk before reading the next one. When a sink is supplied,
    /// the revision references those groups but the response retains only the root and manifests.
    /// A single chunk keeps the complete legacy group in the response.
    /// </summary>
    internal static async ValueTask<FsshttpbResponse> BuildChunkedQueryChangesResponseAsync(ulong requestId, Stream content,
        StorageManifestBuilder.StableIdentity identity, ulong knowledgeSequence, IReadOnlyList<int> validatedBoundaries,
        CancellationToken cancellationToken, Func<DataElement, CancellationToken, ValueTask>? emitChunk = null)
    {
        cancellationToken.ThrowIfCancellationRequested();
        long length = content.Length;
        // Reject a root that the object-group reader cannot parse before staging any payloads.
        var planned = ZipChunking.ChunkLengths(length, validatedBoundaries)
            .Take(ObjectGroupDataElement.MaxObjectReferences + 1).ToArray();
        if (planned.Length > ObjectGroupDataElement.MaxObjectReferences)
            throw new InvalidDataException("Too many file chunks for one root object.");
        var buffer = ArrayPool<byte>.Shared.Rent((int)Math.Min(length, FsshttpdChunker.DefaultChunkSize));
        try
        {
            content.Position = 0;
            if (planned.Length == 1)
            {
                var bytes = buffer.AsMemory(0, planned[0]);
                await content.ReadExactlyAsync(bytes, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                return BuildLegacyResponse(requestId, bytes, identity, knowledgeSequence);
            }

            using var graph = new ChunkedFileGraph(identity, planned.Length, keepGroups: emitChunk is null);
            foreach (int count in planned)
            {
                var bytes = buffer.AsMemory(0, count);
                await content.ReadExactlyAsync(bytes, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                if (graph.Add(bytes) is { } group && emitChunk is not null)
                    await emitChunk(group, cancellationToken);
            }
            cancellationToken.ThrowIfCancellationRequested();
            return graph.BuildResponse(requestId, knowledgeSequence, length);
        }
        finally { ArrayPool<byte>.Shared.Return(buffer, clearArray: true); }
    }

    private sealed class ChunkedFileGraph(StorageManifestBuilder.StableIdentity identity, int chunkCount,
        bool keepGroups = true) : IDisposable
    {
        private readonly List<DataElement>? _groups = keepGroups ? new(chunkCount) : null;
        private readonly List<ExGuid> _groupIds = new(chunkCount);
        private readonly List<ExGuid> _leaves = new(chunkCount);
        private readonly HashSet<Guid> _seen = [];
        private readonly IncrementalHash _hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);

        internal DataElement? Add(ReadOnlyMemory<byte> bytes)
        {
            var chunk = IdentifyChunk(_hash, bytes.Span);
            _leaves.Add(chunk.Leaf);
            if (!_seen.Add(chunk.Id)) return null;
            var group = chunk.CreateGroup(bytes, new(identity.SerialGuid, 5UL + (ulong)_groupIds.Count));
            _groupIds.Add(group.DataElementExtendedGuid);
            _groups?.Add(group);
            return group;
        }

        internal FsshttpbResponse BuildResponse(ulong requestId, ulong knowledgeSequence, long length)
        {
            var root = FileObjectGroupSerializer.Serialize(
            [
                new(identity.ObjectGuid, FsshttpdNodeSerializer.SerializeSimpleRoot((ulong)length), _leaves),
            ]);
            return StorageManifestBuilder.BuildResponse(requestId, identity, knowledgeSequence, root, _groupIds, _groups);
        }

        public void Dispose() => _hash.Dispose();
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
