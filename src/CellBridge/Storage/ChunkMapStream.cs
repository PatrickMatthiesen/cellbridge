using System.Collections;
using System.Security.Cryptography;

namespace CellBridge.Storage.Abstractions;

/// <summary>
/// Lazy seekable read-only stream over an FSSHTTPD <see cref="FileChunkMap"/>.
/// Fetches and SHA-256-verifies only the chunks whose byte ranges are actually read,
/// with a bounded LRU cache shared by independent read views.
/// </summary>
public sealed class ChunkMapStream : Stream
{
    private const long DefaultCacheBudgetBytes = 4L * 1024 * 1024;
    private readonly FileChunkMap _map;
    private readonly bool _requirePrefetchedReads;
    private SharedReader? _reader;
    private BatchPlan? _plan;
    private long _position;
    private int _lastSliceIndex = -1;

    public ChunkMapStream(
        FileChunkMap map,
        IContentStore content,
        long maxObjectBytes,
        long cacheBudgetBytes = DefaultCacheBudgetBytes)
        : this(map, content, maxObjectBytes, null, cacheBudgetBytes) { }

    internal ChunkMapStream(FileChunkMap map, IContentStore content, long maxObjectBytes,
        IReadOnlyDictionary<string, PreparedContent>? inMemoryElements,
        long cacheBudgetBytes = DefaultCacheBudgetBytes)
    {
        ArgumentNullException.ThrowIfNull(map);
        ArgumentNullException.ThrowIfNull(content);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxObjectBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(cacheBudgetBytes);
        _map = map;
        _reader = new SharedReader(map, content, maxObjectBytes, inMemoryElements, cacheBudgetBytes);
    }

    private ChunkMapStream(ChunkMapStream source, SharedReader reader, bool requirePrefetchedReads)
    {
        _map = source._map;
        _reader = reader;
        _requirePrefetchedReads = requirePrefetchedReads;
        Package = source.Package;
        ZipIndex = source.ZipIndex;
        MaxRetainedCacheBytes = source.MaxRetainedCacheBytes;
    }

    public FileChunkMap ChunkMap => _map;
    public DocumentPackage? Package { get; internal init; }
    public ValidatedZipIndex? ZipIndex { get; internal init; }
    internal long MaxRetainedCacheBytes { get; init; }

    public override bool CanRead => Volatile.Read(ref _reader) is not null;
    public override bool CanSeek => CanRead;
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
        var reader = GetReader();
        if (buffer.IsEmpty || _position >= _map.TotalLength)
            return 0;

        int totalRead = 0;
        while (!buffer.IsEmpty && _position < _map.TotalLength)
        {
            int sliceIndex = LocateSlice(_position);
            var slice = _map.Slices[sliceIndex];
            var sliceBytes = reader.ReadSlice(sliceIndex, ReadEnd(buffer.Length), _requirePrefetchedReads);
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
        var reader = GetReader();
        cancellationToken.ThrowIfCancellationRequested();
        if (buffer.IsEmpty || _position >= _map.TotalLength)
            return 0;

        int totalRead = 0;
        while (!buffer.IsEmpty && _position < _map.TotalLength)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int sliceIndex = LocateSlice(_position);
            var slice = _map.Slices[sliceIndex];
            // A seek outside the announced order cancels read-ahead for this cursor.
            if (_plan is { } plan && !plan.Select(sliceIndex)) _plan = null;
            var sliceBytes = await reader.ReadSliceAsync(sliceIndex, ReadEnd(buffer.Length), cancellationToken,
                    _plan?.Slices, _plan?.Index ?? 0)
                .ConfigureAwait(false);
            cancellationToken.ThrowIfCancellationRequested();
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

    /// <summary>Creates an independent cursor over the same map and verified content cache.</summary>
    internal ChunkMapStream CreateIndependentView() => new(this, GetReader(), _requirePrefetchedReads);

    /// <summary>Creates an independent cursor whose synchronous reads require cached content.</summary>
    internal ChunkMapStream CreatePrefetchedView() => new(this, GetReader(), requirePrefetchedReads: true);

    internal long CacheBudgetBytes => GetReader().CacheBudgetBytes;

    // The LRU can retain one element larger than its ordinary budget.
    internal static long GetSelectedCacheUpperBound(FileChunkMap map) =>
        Math.Min(map.PhysicalBytes, Math.Max(DefaultCacheBudgetBytes, map.LargestElementBytes));

    internal void ObserveElementLoads(Action observer) => GetReader().ElementLoading = observer;

    internal void ClearElementCache() => GetReader().ClearElementCache();

    // The cursor will read just these ranges, in order. Supply the next group of
    // slice indices to the existing bounded batch reader on a cache miss. Unlike
    // WarmRangesAsync this never pulls a large response into cache up front.
    internal void PlanBatchReads(IReadOnlyList<(long Offset, long Length)> ranges)
    {
        ThrowIfDisposed();
        foreach (var (offset, length) in ranges)
            if (offset < 0 || length < 0 || offset > _map.TotalLength || length > _map.TotalLength - offset)
                throw new ArgumentOutOfRangeException(nameof(ranges), "Requested range is outside the chunk map.");
        _plan = new BatchPlan(_map, ranges);
    }

    private sealed class BatchPlan(FileChunkMap map, IReadOnlyList<(long Offset, long Length)> ranges)
    {
        private int nextRange;
        private int nextSlice;
        private int lastSlice = -1;
        private long end;
        internal List<int> Slices { get; } = new(64);
        internal int Index { get; private set; }

        internal bool Select(int slice)
        {
            if (Index < Slices.Count && Slices[Index] == slice) return true;
            if (++Index < Slices.Count) return Slices[Index] == slice;

            Index = 0;
            Slices.Clear();
            while (Slices.Count < 64)
            {
                if (nextSlice >= map.Slices.Length || map.Slices[nextSlice].StartOffset >= end)
                {
                    if (nextRange == ranges.Count) break;
                    var (offset, length) = ranges[nextRange++];
                    if (length == 0) continue;
                    nextSlice = map.FindSliceIndex(offset);
                    end = offset + length;
                }
                if (nextSlice != lastSlice) Slices.Add(nextSlice);
                lastSlice = nextSlice++;
            }
            return Slices.Count > 0 && Slices[0] == slice;
        }
    }

    internal async ValueTask WarmRangesAsync(IReadOnlyList<(long Offset, long Length)> ranges,
        CancellationToken cancellationToken)
    {
        var reader = GetReader();
        cancellationToken.ThrowIfCancellationRequested();
        if (ranges.Count == 0) return;

        var slices = new List<int>();
        var seen = new HashSet<int>();
        foreach (var (offset, length) in ranges)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (offset < 0 || length < 0 || offset > _map.TotalLength || length > _map.TotalLength - offset)
                throw new ArgumentOutOfRangeException(nameof(ranges), "Requested range is outside the chunk map.");
            if (length == 0) continue;

            long end = offset + length;
            for (int index = _map.FindSliceIndex(offset); index < _map.Slices.Length && _map.Slices[index].StartOffset < end; index++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (seen.Add(index)) slices.Add(index);
            }
        }

        for (int i = 0; i < slices.Count; i++)
            await reader.ReadSliceAsync(slices[i], 0, cancellationToken, slices, i).ConfigureAwait(false);
    }

    private long ReadEnd(int count) => _position + Math.Min(_map.TotalLength - _position, count);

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

    public override void Flush() { }
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

    protected override void Dispose(bool disposing)
    {
        // A live view or an already-started read keeps its own reference to the shared reader.
        Interlocked.Exchange(ref _reader, null);
        base.Dispose(disposing);
    }

    private void ThrowIfDisposed() => ObjectDisposedException.ThrowIf(!CanRead, this);

    private SharedReader GetReader() => Volatile.Read(ref _reader) ?? throw new ObjectDisposedException(nameof(ChunkMapStream));

    private sealed class SharedReader(FileChunkMap map, IContentStore content, long maxObjectBytes,
        IReadOnlyDictionary<string, PreparedContent>? inMemoryElements, long cacheBudgetBytes)
    {
        private readonly Lock _cacheLock = new();
        // A waiting view rechecks the cache after the active miss or batch finishes. Each
        // caller keeps its own cancellation token and can retry a miss another view failed.
        private readonly SemaphoreSlim _loadGate = new(1, 1);
        private readonly Dictionary<string, LinkedListNode<CachedElement>> _cache = new(StringComparer.Ordinal);
        private readonly LinkedList<CachedElement> _lru = new();
        private readonly BitArray _verifiedSlices = new(map.Slices.Length);
        private long _cachedBytes;

        internal long CacheBudgetBytes => cacheBudgetBytes;
        internal Action? ElementLoading { get; set; }

        internal void ClearElementCache()
        {
            lock (_cacheLock)
            {
                _cache.Clear();
                _lru.Clear();
                _cachedBytes = 0;
            }
        }

        internal ReadOnlyMemory<byte> ReadSlice(int index, long end, bool requirePrefetchedReads)
        {
            var slice = map.Slices[index];
            if (TryGetElement(slice.ElementHandle, out var cached))
                return ExtractAndVerifySlice(index, slice, cached);
            if (requirePrefetchedReads)
                throw new InvalidDataException("The requested chunk was not prefetched.");

            // A synchronous caller may have a single-threaded synchronization context.
            // Start the fallback read without capturing that context in the store.
            var context = SynchronizationContext.Current;
            ValueTask<ReadOnlyMemory<byte>> pending;
            try
            {
                if (context is not null) SynchronizationContext.SetSynchronizationContext(null);
                pending = ReadSliceAsync(index, end, default);
            }
            finally
            {
                if (context is not null) SynchronizationContext.SetSynchronizationContext(context);
            }
            return pending.IsCompletedSuccessfully ? pending.Result : pending.AsTask().GetAwaiter().GetResult();
        }

        internal async ValueTask<ReadOnlyMemory<byte>> ReadSliceAsync(int index, long end, CancellationToken ct,
            List<int>? warmSlices = null, int warmIndex = 0)
        {
            ct.ThrowIfCancellationRequested();
            var slice = map.Slices[index];
            if (!TryGetElement(slice.ElementHandle, out var bytes))
            {
                await _loadGate.WaitAsync(ct).ConfigureAwait(false);
                try
                {
                    if (!TryGetElement(slice.ElementHandle, out bytes))
                        bytes = await LoadElementAsync(index, end, warmSlices, warmIndex, ct).ConfigureAwait(false);
                }
                finally { _loadGate.Release(); }
            }
            ct.ThrowIfCancellationRequested();
            return ExtractAndVerifySlice(index, slice, bytes);
        }

        private async ValueTask<byte[]> LoadElementAsync(int index, long end, List<int>? warmSlices, int warmIndex,
            CancellationToken ct)
        {
            ElementLoading?.Invoke();
            var handle = map.Slices[index].ElementHandle;
            if (content is not IContentBatchReader)
            {
                var bytes = await content.ReadVerifiedAsync(handle, maxObjectBytes, ct).ConfigureAwait(false);
                ct.ThrowIfCancellationRequested();
                lock (_cacheLock) CacheElement(handle.Key, bytes);
                return bytes;
            }

            // Only admit slices named by the warm-up or intersecting the current read.
            long limit = Math.Min(1024 * 1024, cacheBudgetBytes);
            var handles = new Dictionary<string, ContentHandle>(StringComparer.Ordinal) { [handle.Key] = handle };
            long size = handle.Length;
            int first = warmSlices is null ? index + 1 : warmIndex + 1;
            int count = warmSlices?.Count ?? map.Slices.Length;
            lock (_cacheLock)
            {
                for (int next = first; next < count && handles.Count < 64; next++)
                {
                    ct.ThrowIfCancellationRequested();
                    var slice = map.Slices[warmSlices is null ? next : warmSlices[next]];
                    if (warmSlices is null && slice.StartOffset >= end) break;
                    var candidate = slice.ElementHandle;
                    if (handles.ContainsKey(candidate.Key) || _cache.ContainsKey(candidate.Key) ||
                        inMemoryElements?.ContainsKey(candidate.Key) == true) continue;
                    if (candidate.Length > limit - size) break;
                    size += candidate.Length;
                    handles.Add(candidate.Key, candidate);
                }
            }
            var batch = await content.ReadManyVerifiedAsync(handles.Values, maxObjectBytes, ct).ConfigureAwait(false);
            ct.ThrowIfCancellationRequested();
            lock (_cacheLock)
                foreach (var (key, bytes) in batch) CacheElement(key, bytes);
            return batch[handle.Key];
        }

        private bool TryGetElement(ContentHandle handle, out ReadOnlyMemory<byte> bytes)
        {
            if (inMemoryElements is not null && inMemoryElements.TryGetValue(handle.Key, out var overlay))
            {
                if (overlay.Handle != handle || overlay.Bytes.LongLength != handle.Length)
                    throw new StorageCorruptionException("In-memory content disagrees with its referenced handle.");
                StorageLimits.Check("content read bytes", handle.Length, maxObjectBytes);
                bytes = overlay.Bytes;
                return true;
            }
            lock (_cacheLock)
            {
                if (_cache.TryGetValue(handle.Key, out var node))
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
        }

        private void CacheElement(string key, byte[] bytes)
        {
            // Keep one active element if it alone exceeds the cache budget. Use subtraction
            // so even a cache budget of long.MaxValue cannot overflow the comparison.
            while (bytes.LongLength > cacheBudgetBytes - _cachedBytes && _lru.First is { } oldest)
            {
                _cache.Remove(oldest.Value.Key);
                _lru.RemoveFirst();
                _cachedBytes -= oldest.Value.Bytes.LongLength;
            }
            _cache.Add(key, _lru.AddLast(new CachedElement(key, bytes)));
            _cachedBytes += bytes.LongLength;
        }

        private ReadOnlyMemory<byte> ExtractAndVerifySlice(int index, FileChunkSlice slice, ReadOnlyMemory<byte> elementBytes)
        {
            if (slice.OffsetInElement + (long)slice.Length > elementBytes.Length)
                throw new StorageCorruptionException("Chunk slice bounds exceed its physical storage element.");
            var data = elementBytes.Slice(slice.OffsetInElement, slice.Length);
            lock (_cacheLock)
                if (_verifiedSlices[index]) return data;

            // Each fill verifies the same immutable handle. Hash outside the
            // shared lock so unrelated readers can keep using the cache.
            bool matchesElement = slice.OffsetInElement == 0 && slice.Length == elementBytes.Length &&
                string.Equals(slice.DataSha256, slice.ElementHandle.Sha256, StringComparison.Ordinal);
            if (!matchesElement && Convert.ToHexStringLower(SHA256.HashData(data.Span)) != slice.DataSha256)
                throw new StorageCorruptionException("Chunk slice content disagrees with its verified Merkle leaf digest.");
            lock (_cacheLock) _verifiedSlices[index] = true;
            return data;
        }

        private readonly record struct CachedElement(string Key, byte[] Bytes);
    }
}
