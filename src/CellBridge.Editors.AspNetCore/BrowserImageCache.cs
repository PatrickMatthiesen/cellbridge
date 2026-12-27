using CellBridge.AspNetCore;
using CellBridge.Client;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Editors.AspNetCore;

internal sealed class BrowserImageCache(CancellationToken stopping, TimeProvider clock, long sizeLimit = 32 * 1024 * 1024)
    : IDisposable
{
    private const int MaxConcurrentLoads = 2;
    private static readonly TimeSpan Lifetime = TimeSpan.FromMinutes(2);
    private readonly CancellationTokenSource _shutdown = CancellationTokenSource.CreateLinkedTokenSource(stopping);
    private readonly SemaphoreSlim _loadSlots = new(MaxConcurrentLoads, MaxConcurrentLoads);
    private readonly object _gate = new();
    private readonly Dictionary<ImageKey, LinkedListNode<Entry>> _entries = [];
    private readonly LinkedList<Entry> _leastRecentlyUsed = [];
    private readonly Dictionary<(CellBridgeDocumentService, ImageKey), ImageLoad> _loads = [];
    private long _size;
    private bool _disposed;

    internal void Store(DocumentPackage package, string extension, IEnumerable<BrowserImage> images) =>
        StoreProjection(package, extension, UniqueImages(images));

    internal async ValueTask<(BrowserImage? Image, bool Loaded)> GetAsync(CellBridgeDocumentService documents,
        DocumentPackage package, string extension, string digest,
        Func<CancellationToken, Task<IEnumerable<BrowserImage>>> read, CancellationToken ct, bool metadataOnly = false)
    {
        var key = new ImageKey(package, extension, digest);
        var (image, loaded) = await FindOrLoadAsync(documents, key, read, source: null, ct);
        if (image is null || image.HasBytes || metadataOnly) return (image, loaded);
        // Share package projection across pictures, but read each requested
        // payload independently. A cancelled client releases only its own wait.
        var (materialized, _) = await FindOrLoadAsync(documents, key, read, image, ct);
        return (materialized, true);
    }

    private async ValueTask<(BrowserImage? Image, bool Loaded)> FindOrLoadAsync(CellBridgeDocumentService documents,
        ImageKey imageKey, Func<CancellationToken, Task<IEnumerable<BrowserImage>>> read, BrowserImage? source, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        var (package, extension, _) = imageKey;
        string digest = imageKey.Digest!;
        var projection = imageKey with { Digest = null };
        var loadKey = (documents, source is null ? projection : imageKey);
        ImageLoad load;
        lock (_gate)
        {
            ObjectDisposedException.ThrowIf(_disposed, this);
            _shutdown.Token.ThrowIfCancellationRequested();
            var now = clock.GetUtcNow();
            if (Find(imageKey, now)?.Image is { } cached && (source is null || cached.HasBytes))
                return (cached, false);
            if (source is null && Find(projection, now)?.Digests is { } known && !known.Contains(digest))
                return (null, false);
            if (!_loads.TryGetValue(loadKey, out load!))
            {
                load = new ImageLoad(LoadAsync, _shutdown.Token);
                _loads.Add(loadKey, load);
            }
            load.Waiters++;
        }

        // Each request authorizes independently, including after a shared read.
        var task = load.Images.Value;
        try
        {
            var result = await task.WaitAsync(ct);
            var image = result.Image ?? result.Projection?.GetValueOrDefault(digest);
            if (image is not null)
            {
                lock (_gate)
                {
                    if (!_disposed && !_shutdown.IsCancellationRequested)
                    {
                        if (image.HasBytes && _entries.TryGetValue(imageKey, out var existing) && existing.Value.Image?.HasBytes == false)
                            Remove(existing);
                        Admit(new(imageKey, ImageSize(image), clock.GetUtcNow() + Lifetime, Image: image), evict: true);
                    }
                }
            }
            return (image, true);
        }
        finally
        {
            bool last;
            lock (_gate)
            {
                last = --load.Waiters == 0;
                if ((last || task.IsFaulted || task.IsCanceled) && _loads.GetValueOrDefault(loadKey) == load)
                    _loads.Remove(loadKey);
            }
            if (last)
            {
                using var cancellation = load.Cancellation;
                if (!task.IsCompleted) await cancellation.CancelAsync();
                await ((Task)task).ConfigureAwait(ConfigureAwaitOptions.SuppressThrowing);
            }
        }

        async Task<LoadResult> LoadAsync(CancellationToken token)
        {
            // Keep the slot until I/O finishes, even if the last waiter cancels.
            await _loadSlots.WaitAsync(token);
            try
            {
                if (source is not null)
                {
                    var bytes = await source.LoadAsync(documents.Provider, token);
                    token.ThrowIfCancellationRequested();
                    return new(Image: bytes);
                }
                var images = UniqueImages(await read(token));
                token.ThrowIfCancellationRequested();
                StoreProjection(package, extension, images, digest);
                return new(Projection: images);
            }
            finally
            {
                _loadSlots.Release();
            }
        }
    }

    private void StoreProjection(DocumentPackage package, string extension, Dictionary<string, BrowserImage> images,
        string? requestedDigest = null)
    {
        lock (_gate)
        {
            if (_disposed || _shutdown.IsCancellationRequested) return;
            var now = clock.GetUtcNow();
            var expires = now + Lifetime;
            var index = new Entry(new(package, extension, null), 512L + 128L * images.Count, expires,
                Digests: images.Keys.ToHashSet(StringComparer.Ordinal));
            var fits = index.Size + images.Values.Sum(ImageSize) <= sizeLimit;

            // Protect siblings from the evictions needed to admit a complete projection.
            if (fits)
                foreach (var digest in images.Keys)
                    Find(new(package, extension, digest), now);
            Find(index.Key, now);
            Admit(index, evict: true);
            // An oversized projection may fill unused space. On a cold read, reserve up to
            // half the cache for the requested image and its next siblings in document order.
            // Sequential requests can then use that part of the projection before opening it again.
            foreach (var image in images.Values)
                Admit(new(new(package, extension, image.Digest), ImageSize(image), expires, Image: image), evict: fits);
            if (!fits && requestedDigest is not null)
            {
                var prefetch = sizeLimit / 2;
                foreach (var image in images.Values.SkipWhile(image => image.Digest != requestedDigest))
                {
                    var size = ImageSize(image);
                    if ((prefetch -= size) < 0) break;
                    var key = new ImageKey(package, extension, image.Digest);
                    if (Find(key, now) is null)
                        Admit(new(key, size, expires, Image: image), evict: true);
                }
            }
        }
    }

    private Entry? Find(ImageKey key, DateTimeOffset now)
    {
        if (!_entries.TryGetValue(key, out var node)) return null;
        if (node.Value.Expires <= now)
        {
            Remove(node);
            return null;
        }
        _leastRecentlyUsed.Remove(node);
        _leastRecentlyUsed.AddLast(node);
        return node.Value;
    }

    private void Admit(Entry entry, bool evict)
    {
        if (_entries.ContainsKey(entry.Key) || entry.Size > sizeLimit) return;
        while (_size + entry.Size > sizeLimit)
        {
            if (!evict) return;
            Remove(_leastRecentlyUsed.First!);
        }
        _entries.Add(entry.Key, _leastRecentlyUsed.AddLast(entry));
        _size += entry.Size;
    }

    private void Remove(LinkedListNode<Entry> node)
    {
        _entries.Remove(node.Value.Key);
        _leastRecentlyUsed.Remove(node);
        _size -= node.Value.Size;
    }

    private static Dictionary<string, BrowserImage> UniqueImages(IEnumerable<BrowserImage> images)
    {
        var unique = new Dictionary<string, BrowserImage>(StringComparer.Ordinal);
        foreach (var image in images)
            unique.TryAdd(image.Digest, image);
        return unique;
    }

    private static long ImageSize(BrowserImage image) => image.CacheSize + 512;

    public void Dispose()
    {
        lock (_gate)
        {
            if (_disposed) return;
            _disposed = true;
            _loads.Clear();
            _entries.Clear();
            _leastRecentlyUsed.Clear();
            _size = 0;
        }

        using (_shutdown)
            _shutdown.Cancel();
    }

    private readonly record struct ImageKey(DocumentPackage Package, string Extension, string? Digest);

    private sealed record Entry(ImageKey Key, long Size, DateTimeOffset Expires,
        BrowserImage? Image = null, HashSet<string>? Digests = null);

    private readonly record struct LoadResult(Dictionary<string, BrowserImage>? Projection = null, BrowserImage? Image = null);

    private sealed class ImageLoad
    {
        internal readonly CancellationTokenSource Cancellation;
        internal readonly Lazy<Task<LoadResult>> Images;
        internal int Waiters;

        internal ImageLoad(Func<CancellationToken, Task<LoadResult>> read, CancellationToken stopping)
        {
            Cancellation = CancellationTokenSource.CreateLinkedTokenSource(stopping);
            Images = new(() => read(Cancellation.Token));
        }
    }
}
