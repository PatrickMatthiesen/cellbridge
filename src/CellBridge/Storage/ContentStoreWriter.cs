namespace CellBridge.Storage.Abstractions;

/// <summary>Writes bounded batches when the provider supports them.</summary>
public static class ContentStoreWriter
{
    internal static async ValueTask<IReadOnlyList<ContentHandle>> WritePreparedCreateAsync(this IContentStore store,
        PreparedContent[] contents, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(store);
        if (store is IPreparedContentWriter)
        {
            await WritePreparedAsync(store, contents, cancellationToken);
            return contents.Select(item => item.Handle).ToArray();
        }

        // A store that has no reservation may choose its own object keys.
        return await WriteExternalAsync(store, contents, cancellationToken);
    }

    private static ValueTask<IReadOnlyList<ContentHandle>> WriteExternalAsync(IContentStore store,
        PreparedContent[] contents, CancellationToken cancellationToken) =>
        WriteBatchesAsync(store, contents.Select(item => (ReadOnlyMemory<byte>)item.Bytes).ToArray(),
            contents, cancellationToken);

    internal static async ValueTask WritePreparedAsync(this IContentStore store, PreparedContent[] contents,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (store is not IPreparedContentWriter prepared)
        {
            // External providers receive ordinary writes and must return the reserved identities.
            var written = await WriteExternalAsync(store, contents, cancellationToken);
            if (!contents.Select(item => item.Handle).SequenceEqual(written))
                throw new StorageCorruptionException("Staged content differs from its document reservation.");
            return;
        }
        for (int offset = 0; offset < contents.Length;)
        {
            int count = BatchSize(contents, offset, static item => item.Bytes.Length);
            var batch = count == contents.Length ? contents : contents[offset..(offset + count)];
            await prepared.WritePreparedAsync(batch, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            offset += count;
        }
    }

    public static ValueTask<IReadOnlyList<ContentHandle>> WriteManyAsync(this IContentStore store,
        IReadOnlyList<ReadOnlyMemory<byte>> contents, CancellationToken cancellationToken = default) =>
        WriteBatchesAsync(store, contents, null, cancellationToken);

    private static async ValueTask<IReadOnlyList<ContentHandle>> WriteBatchesAsync(IContentStore store,
        IReadOnlyList<ReadOnlyMemory<byte>> contents, PreparedContent[]? prepared, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(store);
        ArgumentNullException.ThrowIfNull(contents);
        var handles = new ContentHandle[contents.Count];
        // Keep provider commands and lock sets bounded even for large graphs.
        for (var offset = 0; offset < contents.Count;)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var count = BatchSize(contents, offset, static item => item.Length);
            var batch = new ReadOnlyMemory<byte>[count];
            for (int i = 0; i < count; i++) batch[i] = contents[offset + i];
            if (store is IContentBatchWriter writer)
            {
                var written = await writer.WriteManyAsync(batch, cancellationToken);
                if (written.Count != count)
                    throw new StorageCorruptionException("Content batch returned an incomplete handle list.");
                for (int i = 0; i < count; i++) handles[offset + i] = written[i];
            }
            else
            {
                for (int i = 0; i < count; i++)
                {
                    var bytes = prepared is null ? batch[i].ToArray() : prepared[offset + i].Bytes;
                    using var stream = new MemoryStream(bytes, writable: false);
                    handles[offset + i] = await store.WriteAsync(stream, cancellationToken);
                }
            }

            // Public batches require an independent digest check. For private
            // save buffers the verified identity is already available.
            if (prepared is not null || store is IContentBatchWriter)
            {
                for (int i = 0; i < count; i++)
                {
                    var expected = prepared?[offset + i].Handle;
                    var digest = expected?.Sha256 ?? Convert.ToHexStringLower(System.Security.Cryptography.SHA256.HashData(batch[i].Span));
                    if (handles[offset + i] is not { Key: not null } handle ||
                        handle.Length != (expected?.Length ?? batch[i].Length) || handle.Sha256 != digest)
                        throw new StorageCorruptionException("Content batch returned a mismatched handle.");
                }
            }
            offset += count;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return handles;
    }

    private static int BatchSize<T>(IReadOnlyList<T> contents, int offset, Func<T, int> lengthOf)
    {
        int count = 0;
        long bytes = 0;
        while (offset + count < contents.Count && count < IContentBatchWriter.MaxBatchObjects)
        {
            var length = lengthOf(contents[offset + count]);
            StorageLimits.Check("batch content bytes", length, IContentBatchWriter.MaxBatchBytes);
            if (bytes + length > IContentBatchWriter.MaxBatchBytes) break;
            bytes += length;
            count++;
        }
        return count;
    }
}
