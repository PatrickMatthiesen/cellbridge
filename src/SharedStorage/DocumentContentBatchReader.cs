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

    internal static async Task<IReadOnlyDictionary<string, byte[]>> ReadAsync(
        Func<IReadOnlyList<string>, IQueryable<ObjectRow>> objects, Func<string[], IQueryable<ChunkRow>> chunks,
        IReadOnlyList<ContentHandle> handles, CancellationToken ct, ContentBatchStaging? staging = null,
        bool sequential = false)
    {
        var payloads = new Dictionary<string, byte[]>(staging is null ? handles.Count : 0, StringComparer.Ordinal);
        foreach (var batch in handles.Chunk(64))
        {
            ct.ThrowIfCancellationRequested();
            await ValidateMetadataAsync(objects, batch, ct);
            var progress = batch.ToDictionary(handle => handle.Key, handle => new Progress(handle, staging is null), StringComparer.Ordinal);
            var keys = batch.Select(handle => handle.Key).ToArray();
            var rows = chunks(keys)
                .OrderBy(row => row.ObjectKey).ThenBy(row => row.Ordinal)
                .Select(row => new { row.ObjectKey, row.Ordinal, row.Bytes });
            if (staging is not null && sequential)
                await StageSequentiallyAsync(rows, progress, staging, ct);
            else
            {
                await foreach (var chunk in rows.AsAsyncEnumerable().WithCancellation(ct))
                {
                    var target = GetTarget(progress, chunk.ObjectKey, chunk.Ordinal);
                    target.CheckChunkLength(chunk.Bytes.Length);
                    if (staging is null) chunk.Bytes.CopyTo(target.Bytes!, target.Position);
                    else await staging.AppendAsync(target.Handle, target.Position, chunk.Bytes, ct);
                    target.Position += chunk.Bytes.Length;
                }
            }
            foreach (var handle in batch)
            {
                ct.ThrowIfCancellationRequested();
                var target = progress[handle.Key];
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
                var target = GetTarget(progress, reader.GetString(0), reader.GetInt32(1));
                var buffer = rented is not null ? rented.AsMemory(0, ChunkBytes)
                    : (await staging.GetBufferAsync(ChunkBytes, ct))[..ChunkBytes];
                await using var stream = reader.GetStream(2);
                int length = await stream.ReadAtLeastAsync(buffer, buffer.Length, throwOnEndOfStream: false, ct);
                // A full buffer still needs an EOF check. Any extra byte makes
                // the row too long and it is rejected before the buffer is used.
                if (length == buffer.Length)
                    length += await stream.ReadAsync(buffer[..1], ct);
                target.CheckChunkLength(length);
                await staging.AppendAsync(target.Handle, target.Position, buffer[..length], ct);
                target.Position += length;
            }
        }
        finally { if (rented is not null) ArrayPool<byte>.Shared.Return(rented, clearArray: true); }
    }

    private static Progress GetTarget(Dictionary<string, Progress> progress, string key, int ordinal)
    {
        if (!progress.TryGetValue(key, out var target) || ordinal != target.Ordinal++)
            throw new StorageCorruptionException("Invalid content chunk sequence.");
        return target;
    }

    private sealed class Progress(ContentHandle handle, bool materialize)
    {
        public ContentHandle Handle { get; } = handle;
        public byte[]? Bytes { get; } = materialize ? GC.AllocateUninitializedArray<byte>((int)handle.Length) : null;
        public int Position { get; set; }
        public int Ordinal { get; set; }

        public void CheckChunkLength(int length)
        {
            if (length is 0 or > ChunkBytes)
                throw new StorageCorruptionException("Invalid content chunk sequence.");
            if (length > Handle.Length - Position)
                throw new StorageCorruptionException("Content exceeds its declared length.");
        }
    }
}
