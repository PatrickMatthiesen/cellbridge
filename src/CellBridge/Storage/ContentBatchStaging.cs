using System.Security.Cryptography;

namespace CellBridge.Storage.Abstractions;

// Relational providers check metadata and ordinals while reading one ordered
// chunk query. Staging checks the actual length and digest of each object.
internal interface IContentBatchStager
{
    ValueTask StageAsync(IReadOnlyCollection<ContentHandle> handles, ContentBatchStaging staging, CancellationToken ct);
}

// Disk staging alternates two blocks from the request's scratch buffer. The
// next block can be read and hashed while the previous write is outstanding.
// Memory-backed destinations accept chunks directly.
internal sealed class ContentBatchStaging(Stream destination, Memory<byte> scratch = default) : IAsyncDisposable
{
    private readonly Dictionary<ContentHandle, long> _offsets = [];
    private readonly IncrementalHash _hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
    private Memory<byte> _block = scratch[..(scratch.Length / 2)];
    private Memory<byte> _other = scratch[(scratch.Length / 2)..];
    private ValueTask _pending;
    private int _used;
    private long _position = destination.Position;
    private ContentHandle? _current;
    private long _start;
    private bool _complete;

    internal int BlockSize => _block.Length;

    internal async ValueTask<Memory<byte>> GetBufferAsync(int minimumLength, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        ArgumentOutOfRangeException.ThrowIfGreaterThan(minimumLength, _block.Length);
        if (_block.Length - _used < minimumLength)
        {
            await DrainAsync();
            ct.ThrowIfCancellationRequested();
            _pending = destination.WriteAsync(_block[.._used], ct);
            (_block, _other) = (_other, _block);
            _used = 0;
        }
        return _block[_used..];
    }

    internal async ValueTask AppendAsync(ContentHandle handle, int offset, ReadOnlyMemory<byte> chunk, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (_current is null)
        {
            _current = handle;
            _start = _position;
        }
        if (_current != handle || offset != _position - _start || chunk.Length > handle.Length - offset ||
            chunk.IsEmpty && handle.Length != 0)
            throw new StorageCorruptionException("Invalid staged content chunk sequence.");

        _hash.AppendData(chunk.Span);
        if (!_block.IsEmpty)
        {
            // Sequential readers can fill the reserved region directly. EF
            // materializes its own array when a host intercepts the query.
            var target = (await GetBufferAsync(chunk.Length, ct))[..chunk.Length];
            if (!chunk.Equals((ReadOnlyMemory<byte>)target)) chunk.CopyTo(target);
            _used += chunk.Length;
        }
        else if (!chunk.IsEmpty) await destination.WriteAsync(chunk, ct);
        _position += chunk.Length;
        if (_position - _start == handle.Length)
        {
            if (Convert.ToHexStringLower(_hash.GetHashAndReset()) != handle.Sha256 || !_offsets.TryAdd(handle, _start))
                throw new StorageCorruptionException("Staged content failed integrity verification.");
            _current = null;
        }
    }

    internal async ValueTask CompleteAsync(CancellationToken ct)
    {
        await DrainAsync();
        ct.ThrowIfCancellationRequested();
        if (_used != 0) await destination.WriteAsync(_block[.._used], ct);
        ct.ThrowIfCancellationRequested();
        if (_current is not null || destination.Position != _position)
            throw new StorageCorruptionException("Content batch did not return a complete verified object.");
        _complete = true;
    }

    internal long OffsetOf(ContentHandle handle) => _complete && _offsets.TryGetValue(handle, out long offset)
        ? offset : throw new StorageCorruptionException("Content batch did not return a complete verified object.");

    private ValueTask DrainAsync()
    {
        var pending = _pending;
        _pending = default;
        return pending;
    }

    public async ValueTask DisposeAsync()
    {
        _hash.Dispose();
        // CompleteAsync observes write failures on the success path. On a
        // failed read, wait for the buffer to be released without replacing
        // the original corruption or cancellation with a second exception.
        await DrainAsync().AsTask().ConfigureAwait(ConfigureAwaitOptions.SuppressThrowing);
    }
}
