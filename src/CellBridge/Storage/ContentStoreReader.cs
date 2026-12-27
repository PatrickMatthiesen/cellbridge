using System.Security.Cryptography;

namespace CellBridge.Storage.Abstractions;

internal interface IContentVerificationSource
{
    // The caller must verify the exact length and hash before using the bytes.
    ValueTask<Stream> OpenReadForVerificationAsync(ContentHandle handle, CancellationToken cancellationToken);
}

/// <summary>Reads an immutable content handle without trusting the provider's stream length.</summary>
public static class ContentStoreReader
{
    /// <summary>Checks all aliases and admission limits before reading, then verifies each returned object.</summary>
    public static async ValueTask<IReadOnlyDictionary<string, byte[]>> ReadManyVerifiedAsync(this IContentStore store,
        IEnumerable<ContentHandle> handles, long maxBytes = int.MaxValue, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(store);
        ArgumentNullException.ThrowIfNull(handles);
        ArgumentOutOfRangeException.ThrowIfNegative(maxBytes);
        cancellationToken.ThrowIfCancellationRequested();
        var unique = UniqueHandles(handles).ToArray();
        foreach (var handle in unique)
        {
            if (handle.Length < 0 || handle.Length > Array.MaxLength)
                throw new StorageCorruptionException("Referenced content length cannot be represented by a byte array.");
            StorageLimits.Check("content read bytes", handle.Length, maxBytes);
        }
        var result = new Dictionary<string, byte[]>(unique.Length, StringComparer.Ordinal);
        if (store is not IContentBatchReader batchReader)
        {
            foreach (var handle in unique)
                result.Add(handle.Key, await store.ReadVerifiedAsync(handle, maxBytes, cancellationToken));
            return result;
        }
        foreach (var batch in unique.Chunk(64))
        {
            cancellationToken.ThrowIfCancellationRequested();
            var payloads = await batchReader.ReadManyAsync(batch, cancellationToken);
            if (payloads.Count != batch.Length)
                throw new StorageCorruptionException("Content batch did not return exactly the requested objects.");
            foreach (var handle in batch)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!payloads.TryGetValue(handle.Key, out var bytes) || bytes is null || bytes.LongLength != handle.Length)
                    throw new StorageCorruptionException("Referenced content is missing or has an invalid length.");
                if (Convert.ToHexStringLower(SHA256.HashData(bytes)) != handle.Sha256)
                    throw new StorageCorruptionException("Referenced content failed SHA-256 verification.");
                result.Add(handle.Key, bytes);
            }
        }
        cancellationToken.ThrowIfCancellationRequested();
        return result;
    }

    public static async ValueTask<byte[]> ReadVerifiedAsync(this IContentStore store, ContentHandle handle,
        long maxBytes = int.MaxValue, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(store);
        ArgumentNullException.ThrowIfNull(handle);
        ArgumentOutOfRangeException.ThrowIfNegative(maxBytes);
        cancellationToken.ThrowIfCancellationRequested();
        if (handle.Length < 0 || handle.Length > Array.MaxLength)
            throw new StorageCorruptionException("Referenced content length cannot be represented by a byte array.");
        StorageLimits.Check("content read bytes", handle.Length, maxBytes);
        await using var source = store is IContentVerificationSource verificationSource
            ? await verificationSource.OpenReadForVerificationAsync(handle, cancellationToken)
            : await store.OpenReadAsync(handle, cancellationToken);
        var bytes = GC.AllocateUninitializedArray<byte>((int)handle.Length);
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        int position = 0;
        while (position < bytes.Length)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int read = await source.ReadAsync(bytes.AsMemory(position, Math.Min(65536, bytes.Length - position)), cancellationToken);
            if (read == 0)
                throw new StorageCorruptionException("Referenced content is shorter than its declared length.");
            hash.AppendData(bytes, position, read);
            position += read;
        }
        cancellationToken.ThrowIfCancellationRequested();
        if (await source.ReadAsync(new byte[1], cancellationToken) != 0)
            throw new StorageCorruptionException("Referenced content exceeds its declared length.");
        if (Convert.ToHexStringLower(hash.GetHashAndReset()) != handle.Sha256)
            throw new StorageCorruptionException("Referenced content failed SHA-256 verification.");
        cancellationToken.ThrowIfCancellationRequested();
        return bytes;
    }

    /// <summary>Checks every alias before content is cached or deduplicated by key.</summary>
    public static IReadOnlyCollection<ContentHandle> UniqueHandles(IEnumerable<ContentHandle> handles)
    {
        var unique = new Dictionary<string, ContentHandle>(StringComparer.Ordinal);
        foreach (var handle in handles)
        {
            if (unique.TryGetValue(handle.Key, out var previous) && previous != handle)
                throw new StorageCorruptionException("Conflicting content handles share the same key.");
            unique[handle.Key] = handle;
        }
        return unique.Values;
    }
}
