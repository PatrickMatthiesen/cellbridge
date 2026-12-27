using System.Security.Cryptography;

namespace CellBridge.Storage.Abstractions;

/// <summary>
/// Lazy seekable read-only stream over an FSSHTTPD <see cref="FileChunkMap"/>.
/// Fetches and SHA-256-verifies only the chunks whose byte ranges are actually read,
/// with a bounded LRU cache so memory stays O(chunk size) even on large files.
/// </summary>
public sealed class ChunkMapStream : Stream
{
    private const long DefaultCacheBudgetBytes = 4L * 1024 * 1024;
    private readonly FileChunkMap _map;
    private readonly IContentStore _content;
    private readonly long _maxObjectBytes;
    private readonly long _cacheBudgetBytes;
    private readonly IReadOnlyDictionary<string, ReadOnlyMemory<byte>>? _inMemoryElements;
    private readonly Dictionary<string, LinkedListNode<CachedElement>> _cache = new(StringComparer.Ordinal);
    private readonly LinkedList<CachedElement> _lru = new();
    private readonly HashSet<int> _verifiedSlices = [];
    private long _cachedBytes;
    private long _position;
    private int _lastSliceIndex = -1;
    private bool _disposed;

    public ChunkMapStream(
        FileChunkMap map,
        IContentStore content,
        long maxObjectBytes,
        long cacheBudgetBytes = DefaultCacheBudgetBytes)
        : this(map, content, maxObjectBytes, null, cacheBudgetBytes) { }

    internal ChunkMapStream(FileChunkMap map, IContentStore content, long maxObjectBytes,
        IReadOnlyDictionary<string, ReadOnlyMemory<byte>>? inMemoryElements,
        long cacheBudgetBytes = DefaultCacheBudgetBytes)
    {
        ArgumentNullException.ThrowIfNull(map);
        ArgumentNullException.ThrowIfNull(content);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxObjectBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(cacheBudgetBytes);
        _map = map;
        _content = content;
        _maxObjectBytes = maxObjectBytes;
        _inMemoryElements = inMemoryElements;
        _cacheBudgetBytes = cacheBudgetBytes;
    }

    public FileChunkMap ChunkMap => _map;
    public DocumentPackage? Package { get; internal init; }
    public ValidatedZipIndex? ZipIndex { get; internal init; }

    public override bool CanRead => !_disposed;
    public override bool CanSeek => !_disposed;
    public override bool CanWrite => false;
    public override long Length
    {
        get { ThrowIfDisposed(); return _map.TotalLength; }
    }

    public override long Position
    {
        get { ThrowIfDisposed(); return _position; }
        set
        {
            ThrowIfDisposed();
            if (value < 0) throw new ArgumentOutOfRangeException(nameof(value));
            _position = value;
        }
    }

    public override long Seek(long offset, SeekOrigin origin)
    {
        ThrowIfDisposed();
        long target = origin switch
        {
            SeekOrigin.Begin => offset,
            SeekOrigin.Current => checked(_position + offset),
            SeekOrigin.End => checked(_map.TotalLength + offset),
            _ => throw new ArgumentOutOfRangeException(nameof(origin)),
        };
        if (target < 0)
            throw new IOException("Cannot seek before the start of the stream.");
        _position = target;
        return _position;
    }

    public override int Read(byte[] buffer, int offset, int count)
    {
        ValidateBufferArguments(buffer, offset, count);
        return Read(buffer.AsSpan(offset, count));
    }

    public override int Read(Span<byte> buffer)
    {
        ThrowIfDisposed();
        if (buffer.IsEmpty || _position >= _map.TotalLength)
            return 0;

        int totalRead = 0;
        while (!buffer.IsEmpty && _position < _map.TotalLength)
        {
            int sliceIndex = LocateSlice(_position);
            var slice = _map.Slices[sliceIndex];
            var elementBytes = LoadElementSync(sliceIndex, buffer.Length);
            var sliceBytes = ExtractAndVerifySlice(sliceIndex, slice, elementBytes);
            int offsetInSlice = checked((int)(_position - slice.StartOffset));
            int available = sliceBytes.Length - offsetInSlice;
            int toCopy = Math.Min(buffer.Length, available);
            sliceBytes.Span.Slice(offsetInSlice, toCopy).CopyTo(buffer);
            _position += toCopy;
            totalRead += toCopy;
            buffer = buffer[toCopy..];
        }
        return totalRead;
    }

    public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken)
    {
        ValidateBufferArguments(buffer, offset, count);
        return ReadAsync(buffer.AsMemory(offset, count), cancellationToken).AsTask();
    }

    public override async ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();
        cancellationToken.ThrowIfCancellationRequested();
        if (buffer.IsEmpty || _position >= _map.TotalLength)
            return 0;

        int totalRead = 0;
        while (!buffer.IsEmpty && _position < _map.TotalLength)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int sliceIndex = LocateSlice(_position);
            var slice = _map.Slices[sliceIndex];
            var elementBytes = await LoadElementAsync(sliceIndex, buffer.Length, cancellationToken).ConfigureAwait(false);
            var sliceBytes = ExtractAndVerifySlice(sliceIndex, slice, elementBytes);
            int offsetInSlice = checked((int)(_position - slice.StartOffset));
            int available = sliceBytes.Length - offsetInSlice;
            int toCopy = Math.Min(buffer.Length, available);
            sliceBytes.Slice(offsetInSlice, toCopy).CopyTo(buffer);
            _position += toCopy;
            totalRead += toCopy;
            buffer = buffer[toCopy..];
        }
        return totalRead;
    }

    /// <summary>Creates an independent read view sharing the same underlying chunk map and content store.</summary>
    internal ChunkMapStream CreateIndependentView()
    {
        ThrowIfDisposed();
        return new ChunkMapStream(_map, _content, _maxObjectBytes, _inMemoryElements, _cacheBudgetBytes)
        {
            Package = Package,
            ZipIndex = ZipIndex,
        };
    }

    private int LocateSlice(long offset)
    {
        if (_lastSliceIndex >= 0 && _lastSliceIndex < _map.Slices.Length)
        {
            var current = _map.Slices[_lastSliceIndex];
            if (offset >= current.StartOffset && offset < current.StartOffset + current.Length)
                return _lastSliceIndex;
            int next = _lastSliceIndex + 1;
            if (next < _map.Slices.Length)
            {
                var nextSlice = _map.Slices[next];
                if (offset >= nextSlice.StartOffset && offset < nextSlice.StartOffset + nextSlice.Length)
                {
                    _lastSliceIndex = next;
                    return next;
                }
            }
        }
        int found = _map.FindSliceIndex(offset);
        if (found < 0)
            throw new StorageCorruptionException("Requested offset is outside the chunk map.");
        _lastSliceIndex = found;
        return found;
    }

    private ReadOnlyMemory<byte> LoadElementSync(int index, int count)
    {
        if (TryGetCached(_map.Slices[index].ElementHandle.Key, out var cached))
            return cached;
        // Synchronous ZIP readers can run on a single-threaded synchronization
        // context. Avoid blocking that context on the provider's continuations.
        if (SynchronizationContext.Current is not null)
            return Task.Run(async () => await LoadElementAsync(index, count, default)).GetAwaiter().GetResult();
        var pending = LoadElementAsync(index, count, default);
        return pending.IsCompletedSuccessfully ? pending.Result : pending.AsTask().GetAwaiter().GetResult();
    }

    private async ValueTask<ReadOnlyMemory<byte>> LoadElementAsync(int index, int count, CancellationToken ct)
    {
        var handle = _map.Slices[index].ElementHandle;
        if (TryGetCached(handle.Key, out var cached))
            return cached;
        if (_content is not IContentBatchReader)
        {
            var bytes = await _content.ReadVerifiedAsync(handle, _maxObjectBytes, ct).ConfigureAwait(false);
            CacheElement(handle.Key, bytes);
            return bytes;
        }

        // Batch only the slices intersecting this particular Read. A one-byte
        // range must never fetch the following leaf, even when it is adjacent.
        long end = _position + Math.Min(_map.TotalLength - _position, count);
        long limit = Math.Min(1024 * 1024, _cacheBudgetBytes);
        var handles = new Dictionary<string, ContentHandle>(StringComparer.Ordinal) { [handle.Key] = handle };
        long size = handle.Length;
        for (int next = index + 1; next < _map.Slices.Length && handles.Count < 64; next++)
        {
            var slice = _map.Slices[next];
            if (slice.StartOffset >= end) break;
            var candidate = slice.ElementHandle;
            if (handles.ContainsKey(candidate.Key) || _cache.ContainsKey(candidate.Key) ||
                _inMemoryElements?.ContainsKey(candidate.Key) == true) continue;
            if (candidate.Length > limit - size) break;
            size += candidate.Length;
            handles.Add(candidate.Key, candidate);
        }
        var batch = await _content.ReadManyVerifiedAsync(handles.Values, _maxObjectBytes, ct).ConfigureAwait(false);
        foreach (var (key, bytes) in batch) CacheElement(key, bytes);
        return batch[handle.Key];
    }

    private bool TryGetCached(string key, out ReadOnlyMemory<byte> bytes)
    {
        if (_inMemoryElements is not null && _inMemoryElements.TryGetValue(key, out bytes))
            return true;
        if (_cache.TryGetValue(key, out var node))
        {
            if (node != _lru.Last)
            {
                _lru.Remove(node);
                _lru.AddLast(node);
            }
            bytes = node.Value.Bytes;
            return true;
        }
        bytes = default;
        return false;
    }

    private void CacheElement(string key, byte[] bytes)
    {
        if (_cache.ContainsKey(key)) return;
        long length = bytes.LongLength;
        // If a single element exceeds the cache budget, evict everything else and retain
        // just this active element so sequential reads through it don't re-fetch it.
        if (length > _cacheBudgetBytes)
        {
            _cache.Clear();
            _lru.Clear();
            _cachedBytes = 0;
        }
        else
        {
            while (_cachedBytes + length > _cacheBudgetBytes && _lru.First is { } oldest)
            {
                _cache.Remove(oldest.Value.Key);
                _lru.RemoveFirst();
                _cachedBytes -= oldest.Value.Bytes.LongLength;
            }
        }
        var node = _lru.AddLast(new CachedElement(key, bytes));
        _cache.Add(key, node);
        _cachedBytes += length;
    }

    private ReadOnlyMemory<byte> ExtractAndVerifySlice(int sliceIndex, FileChunkSlice slice, ReadOnlyMemory<byte> elementBytes)
    {
        if (slice.OffsetInElement < 0 || slice.Length < 0 ||
            slice.OffsetInElement + (long)slice.Length > elementBytes.Length)
            throw new StorageCorruptionException("Chunk slice bounds exceed its physical storage element.");
        var data = elementBytes.Slice(slice.OffsetInElement, slice.Length);
        if (!_verifiedSlices.Contains(sliceIndex))
        {
            var actualSha = Convert.ToHexStringLower(SHA256.HashData(data.Span));
            if (!string.Equals(actualSha, slice.DataSha256, StringComparison.Ordinal))
                throw new StorageCorruptionException("Chunk slice content disagrees with its verified Merkle leaf digest.");
            _verifiedSlices.Add(sliceIndex);
        }
        return data;
    }

    public override void Flush() { }
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

    protected override void Dispose(bool disposing)
    {
        if (!_disposed)
        {
            _disposed = true;
            _cache.Clear();
            _lru.Clear();
            _verifiedSlices.Clear();
            _cachedBytes = 0;
        }
        base.Dispose(disposing);
    }

    private void ThrowIfDisposed() => ObjectDisposedException.ThrowIf(_disposed, this);

    private readonly record struct CachedElement(string Key, byte[] Bytes);
}
