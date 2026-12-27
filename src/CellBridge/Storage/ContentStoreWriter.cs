namespace CellBridge.Storage.Abstractions;

/// <summary>Writes bounded batches when the provider supports them.</summary>
public static class ContentStoreWriter
{
    internal static async ValueTask WritePreparedAsync(this IContentStore store, PreparedContent[] contents,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (store is not IPreparedContentWriter prepared)
        {
            // External providers receive ordinary writes and must return the reserved identities.
            var written = await store.WriteManyAsync(
                contents.Select(item => (ReadOnlyMemory<byte>)item.Bytes).ToArray(), cancellationToken);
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

    public static async ValueTask<IReadOnlyList<ContentHandle>> WriteManyAsync(this IContentStore store,
        IReadOnlyList<ReadOnlyMemory<byte>> contents, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(store);
        ArgumentNullException.ThrowIfNull(contents);
        var handles = new List<ContentHandle>(contents.Count);
        // Keep provider commands and lock sets bounded even for large graphs.
        for (var offset = 0; offset < contents.Count;)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var count = BatchSize(contents, offset, static item => item.Length);
            var batch = contents.Skip(offset).Take(count).ToArray();
            if (store is IContentBatchWriter writer)
            {
                var written = await writer.WriteManyAsync(batch, cancellationToken);
                if (written.Count != batch.Length)
                    throw new StorageCorruptionException("Content batch returned an incomplete handle list.");
                for (var i = 0; i < batch.Length; i++)
                {
                    if (written[i].Length != batch[i].Length || written[i].Sha256 !=
                        Convert.ToHexStringLower(System.Security.Cryptography.SHA256.HashData(batch[i].Span)))
                        throw new StorageCorruptionException("Content batch returned a mismatched handle.");
                    handles.Add(written[i]);
                }
            }
            else
            {
                foreach (var bytes in batch)
                {
                    using var stream = new MemoryStream(bytes.ToArray(), writable: false);
                    handles.Add(await store.WriteAsync(stream, cancellationToken));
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
