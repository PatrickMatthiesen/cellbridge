using CellBridge.Diagnostics;
using System.Security.Cryptography;
using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;

namespace CellBridge.Storage.Shared;

// Created only by the internal save path. A public batch never supplies its own hashes.
internal sealed class PreparedContentBatch(PreparedContent[] items) : IReadOnlyList<ReadOnlyMemory<byte>>
{
    public int Count => items.Length;
    public ReadOnlyMemory<byte> this[int index] => items[index].Bytes;
    internal ContentHandle HandleAt(int index) => items[index].Handle;
    public IEnumerator<ReadOnlyMemory<byte>> GetEnumerator()
    {
        foreach (var item in items) yield return item.Bytes;
    }
    System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
}

internal sealed partial class DocumentContent<TContext> : IContentBatchWriter where TContext : DbContext
{
    public async ValueTask<IReadOnlyList<ContentHandle>> WriteManyAsync(
        IReadOnlyList<ReadOnlyMemory<byte>> contents, CancellationToken cancellationToken = default)
    {
        using var timing = CellBridgeMetrics.Measure(CellBridgePhase.ContentBatch);
        ValidateWriteBatch(contents, cancellationToken);
        if (contents.Count == 0) return Array.Empty<ContentHandle>();
        using (CellBridgeMetrics.Measure(CellBridgePhase.ContentWriterWait))
            await _writers.WaitAsync(cancellationToken);
        try { return await WriteManyCoreAsync(contents, cancellationToken); }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { throw; }
        catch (Exception ex) when (database.IsDatabaseException(ex))
        { throw new StorageUnavailableException("Content batch write failed or its commit outcome is unknown.", ex); }
        finally { _writers.Release(); }
    }

    private async Task<IReadOnlyList<ContentHandle>> WriteManyCoreAsync(
        IReadOnlyList<ReadOnlyMemory<byte>> contents, CancellationToken cancellationToken)
    {
        PreparedWriteBatch prepared;
        using (CellBridgeMetrics.Measure(CellBridgePhase.ContentHashing))
            prepared = PrepareWriteBatch(contents, cancellationToken);
        await using var context = CreateContext();
        Microsoft.EntityFrameworkCore.Storage.IDbContextTransaction openedTransaction;
        using (CellBridgeMetrics.Measure(CellBridgePhase.ContentConnectionAndTransaction))
            openedTransaction = await context.Database.BeginTransactionAsync(cancellationToken);
        await using var transaction = openedTransaction;
        await database.ConfigureAsync(context, cancellationToken);
        await database.CheckConfigurationAsync(context, cancellationToken);
        bool insertedAny;
        using (CellBridgeMetrics.Measure(CellBridgePhase.ContentWrite))
            insertedAny = await WriteManyInTransactionAsync(context, prepared, cancellationToken);
        if (insertedAny)
            using (CellBridgeMetrics.Measure(CellBridgePhase.ContentSaveChanges))
                await context.SaveChangesAsync(cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        using (CellBridgeMetrics.Measure(CellBridgePhase.ContentCommit))
            await transaction.CommitAsync(CancellationToken.None);
        return prepared.Handles;
    }

    internal Task CheckTransactionConfigurationAsync(TContext context, CancellationToken ct) => database.CheckConfigurationAsync(context, ct);
    internal Task EnterWriterAsync(CancellationToken cancellationToken) => _writers.WaitAsync(cancellationToken);
    internal void ExitWriter() => _writers.Release();

    private void ValidateWriteBatch(IReadOnlyList<ReadOnlyMemory<byte>> contents, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(contents);
        cancellationToken.ThrowIfCancellationRequested();
        if (contents.Count > IContentBatchWriter.MaxBatchObjects)
            throw new ArgumentOutOfRangeException(nameof(contents), "A content batch admits at most 64 inputs.");
        long bytes = 0;
        foreach (var content in contents)
        {
            StorageLimits.Check("object bytes", content.Length, _maxObjectBytes);
            bytes = checked(bytes + content.Length);
            StorageLimits.Check("batch content bytes", bytes, IContentBatchWriter.MaxBatchBytes);
        }
    }

    internal PreparedWriteBatch PrepareWriteBatch(IReadOnlyList<ReadOnlyMemory<byte>> contents,
        CancellationToken cancellationToken)
    {
        ValidateWriteBatch(contents, cancellationToken);
        var handles = new ContentHandle[contents.Count];
        var unique = new Dictionary<string, (ContentHandle Handle, ReadOnlyMemory<byte> Bytes)>(StringComparer.Ordinal);
        for (var index = 0; index < contents.Count; index++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var content = contents[index];
            var handle = contents is PreparedContentBatch batch ? batch.HandleAt(index) : HashContent(content.Span);
            handles[index] = handle;
            if (!unique.TryAdd(handle.Key, (handle, content)) && !unique[handle.Key].Bytes.Span.SequenceEqual(content.Span))
                throw new StorageCorruptionException("Conflicting immutable content hashes.");
        }
        return new(handles, unique.OrderBy(pair => pair.Key, StringComparer.Ordinal).Select(pair => pair.Value).ToArray());

        static ContentHandle HashContent(ReadOnlySpan<byte> bytes)
        {
            var digest = Convert.ToHexStringLower(SHA256.HashData(bytes));
            return new(digest, bytes.Length, digest);
        }
    }

    // The caller owns transaction setup and commit. Creation
    // locks for missing objects remain held until that transaction ends.
    internal async Task<bool> WriteManyInTransactionAsync(TContext context,
        PreparedWriteBatch prepared, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (prepared.Unique.Count == 0) return false;
        // Existing objects remain immutable under the caller's publication gate.
        // A missing object may still race with another writer; verify that winner below.
        var keys = prepared.Unique.Select(item => item.Handle.Key).ToArray();
        var existing = await database.ObjectsAtKeys(context, keys).ToDictionaryAsync(row => row.ObjectKey, StringComparer.Ordinal, cancellationToken);
        var missing = prepared.Unique.Where(item => !existing.ContainsKey(item.Handle.Key)).ToArray();
        await VerifyStoredBatchAsync(context, prepared.Unique.Where(item => existing.ContainsKey(item.Handle.Key)), existing, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        if (missing.Length == 0) return false;
        // Preserve the prepared key order when batching creation locks and inserts.
        var inserted = await database.CreateObjectsAsync(context, missing.Select(item => item.Handle).ToArray(), cancellationToken);
        var raced = missing.Where(item => !inserted.Contains(item.Handle.Key)).ToArray();
        if (raced.Length != 0)
        {
            var winners = await database.ObjectsAtKeys(context, raced.Select(item => item.Handle.Key).ToArray())
                .ToDictionaryAsync(row => row.ObjectKey, StringComparer.Ordinal, cancellationToken);
            await VerifyStoredBatchAsync(context, raced, winners, cancellationToken);
        }
        var pending = new List<ChunkRow>(ChunksPerBatch);
        foreach (var item in missing)
        {
            if (!inserted.Contains(item.Handle.Key)) continue;
            var ordinal = 0;
            for (var offset = 0; offset < item.Bytes.Length;)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var count = Math.Min(ChunkSize, item.Bytes.Length - offset);
                pending.Add(new ChunkRow
                {
                    ObjectKey = item.Handle.Key,
                    Ordinal = ordinal++,
                    Bytes = item.Bytes.Slice(offset, count).ToArray(),
                });
                offset += count;
                if (pending.Count == ChunksPerBatch)
                    await SaveChunkBatchAsync(context, pending, cancellationToken);
            }
        }
        if (pending.Count != 0) await SaveChunkBatchAsync(context, pending, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return inserted.Count != 0;
    }

    private async Task VerifyStoredBatchAsync(TContext context, IEnumerable<(ContentHandle Handle, ReadOnlyMemory<byte> Bytes)> items,
        IReadOnlyDictionary<string, ObjectRow> metadata, CancellationToken ct)
    {
        // The batch contract keeps the already hashed input unchanged until completion.
        // Compare each stored byte directly without rehashing or buffering another copy.
        var progress = new Dictionary<string, (ReadOnlyMemory<byte> Remaining, int Ordinal)>(StringComparer.Ordinal);
        foreach (var (handle, bytes) in items)
        {
            if (!metadata.TryGetValue(handle.Key, out var stored) || stored.Length != handle.Length || stored.Sha256 != handle.Sha256)
                throw new StorageCorruptionException("Existing content is missing or has invalid metadata.");
            progress.Add(handle.Key, (bytes, 0));
        }
        if (progress.Count == 0) return;
        var chunks = database.ChunksAtKeys(context, progress.Keys.ToArray()).OrderBy(row => row.ObjectKey).ThenBy(row => row.Ordinal);
        await foreach (var chunk in chunks.AsAsyncEnumerable().WithCancellation(ct))
        {
            if (!progress.TryGetValue(chunk.ObjectKey, out var target) || chunk.Ordinal != target.Ordinal ||
                chunk.Bytes.Length is 0 or > ChunkSize || chunk.Bytes.Length > target.Remaining.Length ||
                !target.Remaining.Span[..chunk.Bytes.Length].SequenceEqual(chunk.Bytes))
                throw new StorageCorruptionException("Existing content chunks failed integrity verification.");
            progress[chunk.ObjectKey] = (target.Remaining[chunk.Bytes.Length..], target.Ordinal + 1);
        }
        if (progress.Values.Any(target => !target.Remaining.IsEmpty))
            throw new StorageCorruptionException("Existing content is incomplete.");
    }

    internal sealed record PreparedWriteBatch(ContentHandle[] Handles,
        IReadOnlyList<(ContentHandle Handle, ReadOnlyMemory<byte> Bytes)> Unique);
}
