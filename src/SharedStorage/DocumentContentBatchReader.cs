using System.Buffers;
using System.Data;
using System.Security.Cryptography;
using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.Shared;

// Shared physical verification. Callers own their EF context, connection and error
// translation; queries retain the provider's existing mapping/seek policy.
internal static class DocumentContentBatchReader
{
    private const int ChunkBytes = 65536;

    internal static ContentHandle[] ValidateHandles(IReadOnlyCollection<ContentHandle> handles, long maximum, CancellationToken ct)
    {
        ArgumentNullException.ThrowIfNull(handles);
        ct.ThrowIfCancellationRequested();
        var unique = ContentStoreReader.UniqueHandles(handles).ToArray();
        foreach (var handle in unique)
        {
            if (handle.Length < 0 || handle.Length > Array.MaxLength)
                throw new StorageCorruptionException("Invalid content handle length.");
            StorageLimits.Check("object bytes", handle.Length, maximum);
        }
        return unique;
    }

    internal static async Task ValidateMetadataAsync(Func<IReadOnlyList<string>, IQueryable<ObjectRow>> objects,
        IReadOnlyList<ContentHandle> handles, CancellationToken ct)
    {
        var keys = handles.Select(handle => handle.Key).ToArray();
        var metadata = await objects(keys).Select(row => new { row.ObjectKey, row.Length, row.Sha256 })
            .ToDictionaryAsync(row => row.ObjectKey, ct);
        foreach (var handle in handles)
            if (!metadata.TryGetValue(handle.Key, out var stored) || stored.Length != handle.Length || stored.Sha256 != handle.Sha256)
                throw new StorageCorruptionException("Referenced content is missing or has invalid metadata.");
    }

    internal static async Task<IReadOnlyDictionary<string, byte[]>> ReadAsync<TContext>(
        IContentQueries<TContext> database, TContext db,
        IReadOnlyList<ContentHandle> handles, CancellationToken ct, ContentBatchStaging? staging = null,
        bool sequential = false) where TContext : DbContext
    {
        var payloads = new Dictionary<string, byte[]>(staging is null ? handles.Count : 0, StringComparer.Ordinal);
        foreach (var batch in handles.Chunk(64))
        {
            ct.ThrowIfCancellationRequested();
            var progress = batch.ToDictionary(handle => handle.Key, handle => new Progress(handle), StringComparer.Ordinal);
            var (objects, chunks) = database.ContentAtKeys(db, batch.Select(handle => handle.Key).ToArray());
            // Filter the object keys once. A left join still returns metadata
            // for empty objects, even when there are no chunks.
            var rows = objects.LeftJoin(chunks, stored => stored.ObjectKey, chunk => chunk.ObjectKey,
                    // Sequential access reads these columns in projection order.
                    (stored, chunk) => new { stored.ObjectKey, stored.Length, stored.Sha256,
                        Ordinal = (int?)chunk!.Ordinal, Bytes = (byte[]?)chunk.Bytes })
                .OrderBy(row => row.ObjectKey).ThenBy(row => row.Ordinal);
            if (staging is not null && sequential)
                await StageSequentiallyAsync(rows, progress, staging, ct);
            else
            {
                await foreach (var row in rows.AsAsyncEnumerable().WithCancellation(ct))
                {
                    var target = VerifyRow(progress, row.ObjectKey, row.Length, row.Sha256, row.Ordinal, staging is null);
                    if (row.Ordinal is null) continue;
                    var bytes = row.Bytes ?? throw new StorageCorruptionException("Invalid content chunk sequence.");
                    target.CheckChunkLength(bytes.Length);
                    if (staging is null) bytes.CopyTo(target.Bytes!, target.Position);
                    else await staging.AppendAsync(target.Handle, target.Position, bytes, ct);
                    target.Position += bytes.Length;
                }
            }
            foreach (var handle in batch)
            {
                ct.ThrowIfCancellationRequested();
                var target = progress[handle.Key];
                if (!target.HasMetadata)
                    throw new StorageCorruptionException("Referenced content is missing or has invalid metadata.");
                if (target.Position != handle.Length)
                    throw new StorageCorruptionException("Content chunks disagree with the declared length.");
                if (staging is not null)
                {
                    if (handle.Length == 0) await staging.AppendAsync(handle, 0, ReadOnlyMemory<byte>.Empty, ct);
                    continue;
                }
                if (Convert.ToHexStringLower(SHA256.HashData(target.Bytes!)) != handle.Sha256)
                    throw new StorageCorruptionException("Content chunks failed integrity verification.");
                payloads.Add(handle.Key, target.Bytes!);
            }
        }
        ct.ThrowIfCancellationRequested();
        return payloads;
    }

    private static async Task StageSequentiallyAsync(IQueryable rows, Dictionary<string, Progress> progress,
        ContentBatchStaging staging, CancellationToken ct)
    {
        await using var command = rows.CreateDbCommand();
        await using var reader = await command.ExecuteReaderAsync(CommandBehavior.SequentialAccess, ct);
        var rented = staging.BlockSize == 0 ? ArrayPool<byte>.Shared.Rent(ChunkBytes) : null;
        try
        {
            while (await reader.ReadAsync(ct))
            {
                var key = reader.GetString(0);
                var length = reader.GetInt64(1);
                var digest = reader.GetString(2);
                int? ordinal = reader.IsDBNull(3) ? null : reader.GetInt32(3);
                var target = VerifyRow(progress, key, length, digest, ordinal, materialize: false);
                if (ordinal is null) continue;
                var buffer = rented is not null ? rented.AsMemory(0, ChunkBytes)
                    : (await staging.GetBufferAsync(ChunkBytes, ct))[..ChunkBytes];
                await using var stream = reader.GetStream(4);
                int chunkLength = await stream.ReadAtLeastAsync(buffer, buffer.Length, throwOnEndOfStream: false, ct);
                // A full buffer still needs an EOF check. Any extra byte makes
                // the row too long and it is rejected before the buffer is used.
                if (chunkLength == buffer.Length)
                    chunkLength += await stream.ReadAsync(buffer[..1], ct);
                target.CheckChunkLength(chunkLength);
                await staging.AppendAsync(target.Handle, target.Position, buffer[..chunkLength], ct);
                target.Position += chunkLength;
            }
        }
        finally { if (rented is not null) ArrayPool<byte>.Shared.Return(rented, clearArray: true); }
    }

    private static Progress VerifyRow(Dictionary<string, Progress> progress, string key, long length, string digest,
        int? ordinal, bool materialize)
    {
        if (!progress.TryGetValue(key, out var target) || target.Handle.Length != length || target.Handle.Sha256 != digest)
            throw new StorageCorruptionException("Referenced content is missing or has invalid metadata.");
        target.ObserveRow(ordinal, materialize);
        return target;
    }

    private sealed class Progress(ContentHandle handle)
    {
        public ContentHandle Handle { get; } = handle;
        public bool HasMetadata { get; private set; }
        public byte[]? Bytes { get; private set; }
        public int Position { get; set; }
        private int _ordinal;

        public void ObserveRow(int? ordinal, bool materialize)
        {
            if (ordinal is int chunkOrdinal)
            {
                if (chunkOrdinal != _ordinal++)
                    throw new StorageCorruptionException("Invalid content chunk sequence.");
            }
            else if (HasMetadata || Handle.Length != 0)
                throw new StorageCorruptionException("Content chunks disagree with the declared length.");

            if (HasMetadata) return;
            HasMetadata = true;
            if (materialize) Bytes = GC.AllocateUninitializedArray<byte>((int)Handle.Length);
        }

        public void CheckChunkLength(int length)
        {
            if (length is 0 or > ChunkBytes)
                throw new StorageCorruptionException("Invalid content chunk sequence.");
            if (length > Handle.Length - Position)
                throw new StorageCorruptionException("Content exceeds its declared length.");
        }
    }
}
