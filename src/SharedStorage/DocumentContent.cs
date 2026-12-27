using System.Buffers;
using System.Security.Cryptography;
using CellBridge.Storage.Abstractions;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Metadata;

namespace CellBridge.Storage.Shared;

/// <summary>Stores immutable content in bounded database chunks and reuses matching objects.</summary>
internal sealed partial class DocumentContent<TContext> : IContentStore where TContext : DbContext
{
    private const int ChunkSize = 65536;
    private const int ChunksPerBatch = 16;
    private const int MemorySpoolLimit = 4 * ChunkSize;
    private readonly IDocumentDatabase<TContext> database;
    private readonly long _maxObjectBytes;
    // Bound chunk staging while allowing independent document transactions to
    // overlap database round trips and commits.
    private readonly SemaphoreSlim _writers = new(16);
    // Delegates belong to this store's options, not a process-wide default model.
    private IModel? _queryModel;
    private readonly Func<TContext, string, CancellationToken, Task<ContentMetadata?>> _contentMetadata =
        EF.CompileAsyncQuery((TContext context, string key, CancellationToken token) =>
            context.Set<ObjectRow>().AsNoTracking().Where(row => row.ObjectKey == key)
                .Select(row => new ContentMetadata { Length = row.Length, Sha256 = row.Sha256 }).SingleOrDefault());
    private readonly Func<TContext, string, IAsyncEnumerable<ChunkProjection>> _contentChunks =
        EF.CompileAsyncQuery((TContext context, string key) =>
            context.Set<ChunkRow>().AsNoTracking().Where(row => row.ObjectKey == key)
                .OrderBy(row => row.Ordinal).Select(row => new ChunkProjection { Ordinal = row.Ordinal, Bytes = row.Bytes }));

    public DocumentContent(IDocumentDatabase<TContext> database, long maxObjectBytes)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxObjectBytes);
        this.database = database;
        _maxObjectBytes = maxObjectBytes;
    }

    public bool Durable => true;
    public bool Shared => true;
    private TContext CreateContext() =>
        database.CreateContext();

    public async ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(source);
        await _writers.WaitAsync(cancellationToken);
        try { return await WriteCoreAsync(source, cancellationToken); }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { throw; }
        catch (Exception ex) when (database.IsDatabaseException(ex))
        { throw new StorageUnavailableException("Content write failed or its commit outcome is unknown.", ex); }
        finally { _writers.Release(); }
    }

    private async ValueTask<ContentHandle> WriteCoreAsync(Stream source, CancellationToken cancellationToken)
    {
        long? sourcePosition = source.CanSeek ? source.Position : null;
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        var buffer = ArrayPool<byte>.Shared.Rent(ChunkSize);
        var snapshotLimit = (int)Math.Min(MemorySpoolLimit, _maxObjectBytes);
        byte[]? snapshot = null;
        FileStream? spool = null;
        try
        {
            long length = 0;
            int read;
            while ((read = await source.ReadAsync(buffer.AsMemory(0, ChunkSize), cancellationToken)) != 0)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var previousLength = length;
                length = checked(length + read);
                StorageLimits.Check("object bytes", length, _maxObjectBytes);
                hash.AppendData(buffer.AsSpan(0, read));
                if (sourcePosition is not null) continue;

                if (spool is null)
                {
                    snapshot ??= ArrayPool<byte>.Shared.Rent(snapshotLimit);
                    if (length <= snapshotLimit)
                    {
                        buffer.AsSpan(0, read).CopyTo(snapshot.AsSpan((int)previousLength));
                        continue;
                    }
                    var temporary = Path.Combine(Path.GetTempPath(), "cellbridge-" + Guid.NewGuid().ToString("N"));
                    spool = ConfidentialFileSystem.CreateFile(temporary, options: FileOptions.Asynchronous | FileOptions.DeleteOnClose);
                    await spool.WriteAsync(snapshot.AsMemory(0, (int)previousLength), cancellationToken);
                    ArrayPool<byte>.Shared.Return(snapshot, clearArray: true);
                    snapshot = null;
                }
                await spool.WriteAsync(buffer.AsMemory(0, read), cancellationToken);
            }
            cancellationToken.ThrowIfCancellationRequested();

            var digest = Convert.ToHexStringLower(hash.GetHashAndReset());
            var handle = new ContentHandle(digest, length, digest);
            await using var context = CreateContext();
            await using var databaseTransaction = await context.Database.BeginTransactionAsync(cancellationToken);
            await database.ConfigureAsync(context, cancellationToken);
            await database.CheckConfigurationAsync(context, cancellationToken);
            var inserted = false;
            if (!await TryVerifyExistingContentAsync(context, handle, cancellationToken))
            {
                await database.Locks.ContentAsync(context, digest, cancellationToken);
                inserted = await database.InsertObjectAsync(context, handle, cancellationToken);
                if (!inserted) await VerifyExistingContentAsync(context, handle, cancellationToken);
            }
            if (inserted)
            {
                using var memory = sourcePosition is null && spool is null
                    ? new MemoryStream(snapshot ?? [], 0, (int)length, writable: false)
                    : null;
                var replay = (Stream?)spool ?? memory ?? source;
                replay.Position = sourcePosition ?? 0;
                await StageChunksAsync(context, replay, handle, buffer, sourcePosition is null ? null : hash, cancellationToken);
                await context.SaveChangesAsync(cancellationToken);
            }
            cancellationToken.ThrowIfCancellationRequested();
            await databaseTransaction.CommitAsync(CancellationToken.None);
            return handle;
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
            if (snapshot is not null) ArrayPool<byte>.Shared.Return(snapshot, clearArray: true);
            if (spool is not null) await spool.DisposeAsync();
        }
    }

    private async Task StageChunksAsync(TContext context, Stream replay, ContentHandle handle, byte[] buffer,
        IncrementalHash? verification, CancellationToken cancellationToken)
    {
        const string changed = "The source stream changed while writing content.";
        var ordinal = 0;
        var pending = new List<ChunkRow>(ChunksPerBatch);
        for (long remaining = handle.Length; remaining > 0;)
        {
            var size = (int)Math.Min(remaining, ChunkSize);
            var read = await replay.ReadAtLeastAsync(buffer.AsMemory(0, size), size,
                throwOnEndOfStream: false, cancellationToken);
            if (read != size) throw new IOException(changed);
            var bytes = buffer.AsSpan(0, size).ToArray();
            verification?.AppendData(bytes);
            pending.Add(new ChunkRow { ObjectKey = handle.Key, Ordinal = ordinal++, Bytes = bytes });
            remaining -= size;
            if (pending.Count == ChunksPerBatch)
                await SaveChunkBatchAsync(context, pending, cancellationToken);
        }

        // A seekable caller's stream can change between the hashing and staging passes.
        // Verify the exact staged bytes and EOF before the transaction can commit.
        if (verification is not null &&
            (await replay.ReadAsync(buffer.AsMemory(0, 1), cancellationToken) != 0 ||
             Convert.ToHexStringLower(verification.GetHashAndReset()) != handle.Sha256))
            throw new IOException(changed);
        if (pending.Count != 0) await SaveChunkBatchAsync(context, pending, cancellationToken);
    }

    private async Task VerifyExistingContentAsync(TContext context, ContentHandle handle, CancellationToken cancellationToken)
    {
        if (!await TryVerifyExistingContentAsync(context, handle, cancellationToken))
            throw new StorageCorruptionException("Existing content is missing.");
    }

    private async Task<bool> TryVerifyExistingContentAsync(TContext context, ContentHandle handle,
        CancellationToken cancellationToken)
    {
        var metadata = await ReadContentMetadataAsync(context, handle.Key, cancellationToken);
        if (metadata is null) return false;
        await VerifyExistingContentAsync(context, handle, metadata, cancellationToken);
        return true;
    }

    private async Task VerifyExistingContentAsync(TContext context, ContentHandle handle,
        ContentMetadata metadata, CancellationToken cancellationToken)
    {
        // Existing objects are immutable. Reclamation requires stopped readers
        // and writers, so ordinary reuse needs no publication gate.
        if (metadata.Length != handle.Length || metadata.Sha256 != handle.Sha256)
            throw new StorageCorruptionException("Existing content has invalid metadata.");
        using var verification = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        long storedLength = 0;
        await foreach (var chunk in ReadContentChunks(context, handle.Key, cancellationToken))
        {
            storedLength = checked(storedLength + chunk.Length);
            if (storedLength > handle.Length)
                throw new StorageCorruptionException("Existing content exceeds its declared length.");
            verification.AppendData(chunk);
        }
        if (storedLength != handle.Length || Convert.ToHexStringLower(verification.GetHashAndReset()) != handle.Sha256)
            throw new StorageCorruptionException("Existing content chunks failed integrity verification.");
    }

    private async Task SaveChunkBatchAsync(TContext context, List<ChunkRow> pending,
        CancellationToken cancellationToken)
    {
        if (!await database.TryInsertChunksAsync(context, pending, cancellationToken))
        {
            context.Set<ChunkRow>().AddRange(pending);
            await context.SaveChangesAsync(cancellationToken);
            foreach (var chunk in pending) context.Entry(chunk).State = EntityState.Detached;
        }
        pending.Clear();
    }

    public async ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(handle);
        if (handle.Key.Length != 64 || handle.Key.Any(c => c is not (>= '0' and <= '9' or >= 'a' and <= 'f')) ||
            handle.Key != handle.Sha256 || handle.Length < 0)
            throw new StorageCorruptionException("Invalid content handle.");
        var context = CreateContext();
        try
        {
            await context.Database.OpenConnectionAsync(cancellationToken);
            var metadata = await ReadContentMetadataAsync(context, handle.Key, cancellationToken);
            if (metadata is null || metadata.Length != handle.Length || metadata.Sha256 != handle.Sha256)
                throw new StorageCorruptionException("Referenced content is missing or has invalid metadata.");
            var rows = ReadContentChunks(context, handle.Key);
            var readCancellation = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
            var chunks = rows.GetAsyncEnumerator(readCancellation.Token);
            return new VerifiedChunkStream(context, chunks, readCancellation, handle);
        }
        catch { await context.DisposeAsync(); throw; }
    }

    private bool UsesCompiledModel(TContext context)
    {
        var model = context.Model;
        return ReferenceEquals(Interlocked.CompareExchange(ref _queryModel, model, null) ?? model, model);
    }

    private Task<ContentMetadata?> ReadContentMetadataAsync(TContext context, string key,
        CancellationToken cancellationToken) => UsesCompiledModel(context)
            ? _contentMetadata(context, key, cancellationToken)
            : context.Set<ObjectRow>().AsNoTracking().Where(row => row.ObjectKey == key)
                .Select(row => new ContentMetadata { Length = row.Length, Sha256 = row.Sha256 })
                .SingleOrDefaultAsync(cancellationToken);

    private async IAsyncEnumerable<byte[]> ReadContentChunks(TContext context, string key,
        [System.Runtime.CompilerServices.EnumeratorCancellation] CancellationToken ct = default)
    {
        var rows = UsesCompiledModel(context)
            ? _contentChunks(context, key)
            : context.Set<ChunkRow>().AsNoTracking().Where(row => row.ObjectKey == key)
                .OrderBy(row => row.Ordinal).Select(row => new ChunkProjection { Ordinal = row.Ordinal, Bytes = row.Bytes }).AsAsyncEnumerable();
        var ordinal = 0;
        await foreach (var row in rows.WithCancellation(ct))
        {
            if (row.Ordinal != ordinal++ || row.Bytes.Length is 0 or > ChunkSize)
                throw new StorageCorruptionException("Invalid content chunk sequence.");
            yield return row.Bytes;
        }
    }

    private sealed class ChunkProjection
    {
        public int Ordinal { get; init; }
        public required byte[] Bytes { get; init; }
    }

    private sealed class ContentMetadata
    {
        public long Length { get; init; }
        public required string Sha256 { get; init; }
    }

}
