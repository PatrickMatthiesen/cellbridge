using System.Security.Cryptography;

namespace CellBridge.Storage.Abstractions;

internal interface IContentVerificationSource
{
    // The caller must verify the exact length and hash before using the bytes.
    ValueTask<Stream> OpenReadForVerificationAsync(ContentHandle handle, CancellationToken cancellationToken);
}

// The store never changes a published file. The caller owns the verified
// read handle and can replay its contents without making a temporary copy.
internal interface IImmutableFileContentSource
{
    ValueTask<FileStream> OpenVerifiedFileAsync(ContentHandle handle, CancellationToken cancellationToken);
}

// Only for stores whose private arrays remain immutable for the lifetime of a read.
// Callers verify the bytes before retaining a view for the response and capture.
internal interface IImmutableContentSource
{
    ReadOnlyMemory<byte> BorrowForVerification(ContentHandle handle, CancellationToken cancellationToken);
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
        foreach (var handle in unique) ValidateLength(handle, maxBytes);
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
                if (!payloads.TryGetValue(handle.Key, out var bytes) || bytes is null)
                    throw new StorageCorruptionException("Referenced content is missing or has an invalid length.");
                Verify(handle, bytes);
                result.Add(handle.Key, bytes);
            }
        }
        cancellationToken.ThrowIfCancellationRequested();
        return result;
    }

    internal static void Verify(ContentHandle handle, ReadOnlySpan<byte> bytes)
    {
        if (bytes.Length != handle.Length)
            throw new StorageCorruptionException("Referenced content is missing or has an invalid length.");
        Span<byte> digest = stackalloc byte[SHA256.HashSizeInBytes];
        SHA256.HashData(bytes, digest);
        if (Convert.ToHexStringLower(digest) != handle.Sha256)
            throw new StorageCorruptionException("Referenced content failed SHA-256 verification.");
    }

    public static async ValueTask<byte[]> ReadVerifiedAsync(this IContentStore store, ContentHandle handle,
        long maxBytes = int.MaxValue, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(store);
        ArgumentNullException.ThrowIfNull(handle);
        ArgumentOutOfRangeException.ThrowIfNegative(maxBytes);
        cancellationToken.ThrowIfCancellationRequested();
        ValidateLength(handle, maxBytes);
        await using var source = await OpenForVerificationAsync(store, handle, cancellationToken);
        var bytes = GC.AllocateUninitializedArray<byte>((int)handle.Length);
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        for (int position = 0; position < bytes.Length;)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(65536, bytes.Length - position);
            int read = await source.ReadAsync(bytes.AsMemory(position, count), cancellationToken);
            if (read == 0)
                throw new StorageCorruptionException("Referenced content is shorter than its declared length.");
            hash.AppendData(bytes.AsSpan(position, read));
            position += read;
        }
        await VerifyEndAsync(source, cancellationToken);
        if (Convert.ToHexStringLower(hash.GetHashAndReset()) != handle.Sha256)
            throw new StorageCorruptionException("Referenced content failed SHA-256 verification.");
        cancellationToken.ThrowIfCancellationRequested();
        return bytes;
    }

    internal static void ValidateLength(ContentHandle handle, long maxBytes)
    {
        if (handle.Length < 0 || handle.Length > Array.MaxLength)
            throw new StorageCorruptionException("Referenced content length cannot be represented by a byte array.");
        StorageLimits.Check("content read bytes", handle.Length, maxBytes);
    }

    // The destination is private scratch space. Only publish its extent after
    // the entire stream passes the same checks as a materialized read.
    internal static async ValueTask StageVerifiedAsync(this IContentStore store, ContentHandle handle,
        ContentBatchStaging staging, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        await using var source = await OpenForVerificationAsync(store, handle, cancellationToken);
        ArgumentOutOfRangeException.ThrowIfZero(staging.BlockSize);
        if (handle.Length == 0) await staging.AppendAsync(handle, 0, default, cancellationToken);
        for (int position = 0; position < handle.Length;)
        {
            int count = (int)Math.Min(staging.BlockSize, handle.Length - position);
            var buffer = (await staging.GetBufferAsync(count, cancellationToken))[..count];
            if (await source.ReadAtLeastAsync(buffer, count, throwOnEndOfStream: false, cancellationToken) != count)
                throw new StorageCorruptionException("Referenced content is shorter than its declared length.");
            await staging.AppendAsync(handle, position, buffer, cancellationToken);
            position += count;
        }
        await VerifyEndAsync(source, cancellationToken);
    }

    private static ValueTask<Stream> OpenForVerificationAsync(IContentStore store, ContentHandle handle, CancellationToken ct) =>
        store is IContentVerificationSource verificationSource
            ? verificationSource.OpenReadForVerificationAsync(handle, ct)
            : store.OpenReadAsync(handle, ct);

    private static async ValueTask VerifyEndAsync(Stream source, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (await source.ReadAsync(new byte[1], cancellationToken) != 0)
            throw new StorageCorruptionException("Referenced content exceeds its declared length.");
        cancellationToken.ThrowIfCancellationRequested();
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
