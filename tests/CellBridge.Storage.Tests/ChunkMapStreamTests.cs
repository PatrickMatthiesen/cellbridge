using System.Security.Cryptography;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Storage.Tests;

public sealed class ChunkMapStreamTests
{
    [Fact]
    public async Task SeekReadAndEvictionOnlyOpenIntersectedElements()
    {
        var store = new TestChunkStore();
        var map = store.Map("abc"u8.ToArray(), "defg"u8.ToArray(), "hi"u8.ToArray());
        await using var stream = new ChunkMapStream(map, store, 10, cacheBudgetBytes: 6);
        Assert.Equal(9, stream.Length);
        Assert.Equal(9, stream.Seek(0, SeekOrigin.End));
        Assert.Equal(-1, stream.ReadByte());
        Assert.Equal(0, stream.Read([]));
        Assert.Throws<IOException>(() => stream.Seek(-10, SeekOrigin.Current));
        Assert.Throws<ArgumentOutOfRangeException>(() => stream.Position = -1);
        Assert.Empty(store.Reads);

        Assert.Equal(5, stream.Seek(-4, SeekOrigin.End));
        byte[] buffer = new byte[8];
        Assert.Equal(4, await stream.ReadAsync(buffer));
        Assert.Equal("fghi"u8.ToArray(), buffer[..4]);
        Assert.Equal(map.Slices.Skip(1).Select(s => s.ElementHandle), store.Reads);
        stream.Position = 7;
        Assert.Equal((int)'h', stream.ReadByte());
        Assert.Equal(2, store.Reads.Count);
        Assert.Equal(1, stream.Seek(1, SeekOrigin.Begin));
        Assert.Equal(4, stream.Read(buffer, 1, 4));
        Assert.Equal("bcde"u8.ToArray(), buffer[1..5]);
        Assert.Equal(map.Slices.Take(2).Select(s => s.ElementHandle), store.Reads.Skip(2));
        Assert.Equal(5, stream.Position);
        Assert.Equal(new[]
        {
            new ValidatedChunkSlice(map.Slices[0].DataSha256, 1, 2),
            new ValidatedChunkSlice(map.Slices[1].DataSha256, 0, 2),
        }, map.GetCoveringSlices(1, 4));
        var record = map.GetCoveringSlices(1, 4);
        Assert.True(map.MatchesCoveringSlices(1, 4, record));
        Assert.False(map.MatchesCoveringSlices(0, 4, record));
        Assert.False(map.MatchesCoveringSlices(1, 3, record));
        Assert.False(map.MatchesCoveringSlices(1, 5, record));
        Assert.False(map.MatchesCoveringSlices(1, 4, record[..1]));
        Assert.False(map.MatchesCoveringSlices(1, 2, record));
        Assert.Empty(map.GetCoveringSlices(map.TotalLength, 0));
        Assert.Throws<ArgumentOutOfRangeException>(() => map.GetCoveringSlices(2, long.MaxValue));
    }

    [Fact]
    public async Task RepeatedLeavesShareOneVerifiedReadAndRespectCancellationAndDisposal()
    {
        var store = new TestChunkStore();
        var map = store.Map([1, 2], [1, 2], [1, 2]);
        var stream = new ChunkMapStream(map, store, 4, cacheBudgetBytes: 1);
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            stream.ReadAsync(new byte[4], new CancellationToken(true)).AsTask());
        Assert.Empty(store.Reads);
        var bytes = new byte[6];
        await stream.ReadExactlyAsync(bytes);
        Assert.Equal(new byte[] { 1, 2, 1, 2, 1, 2 }, bytes);
        Assert.Single(store.Reads);
        await stream.DisposeAsync();
        Assert.False(stream.CanRead);
        Assert.False(stream.CanSeek);
        Assert.Throws<ObjectDisposedException>(() => stream.ReadByte());
        Assert.Throws<ObjectDisposedException>(() => stream.Seek(0, SeekOrigin.Begin));
    }

    [Fact]
    public async Task PlannedReadsBatchDisjointRangesWithoutReadingGapsOrFetchingTheNextWindow()
    {
        var source = new TestChunkStore();
        var map = source.Map(Enumerable.Range(0, 144).Select(i => new byte[] { (byte)i, (byte)i }).ToArray());
        var store = new AsyncBatchStore(source);
        using var stream = new ChunkMapStream(map, store, 64);
        var ranges = Enumerable.Range(0, 72).Reverse().Select(i => (Offset: 4L * i, Length: 2L)).ToArray();
        stream.PlanBatchReads(ranges);
        Assert.Empty(store.Batches);
        var value = new byte[1];
        for (int i = 0; i < ranges.Length; i++)
        {
            stream.Position = ranges[i].Offset;
            await stream.ReadExactlyAsync(value);
            Assert.Equal((byte)(ranges[i].Offset / 2), value[0]);
            await stream.ReadExactlyAsync(value);
            Assert.Equal(i < 64 ? 1 : 2, store.Batches.Count);
        }
        Assert.Equal(ranges.Select(range => map.Slices[(int)(range.Offset / 2)].ElementHandle),
            store.Batches.SelectMany(batch => batch));
    }

    [Fact]
    public async Task PlannedReadsShareAdjacentSlicesAndFallBackAfterAnUnexpectedSeek()
    {
        var source = new TestChunkStore();
        var map = source.Map([1, 2, 3], [4], [5, 6], [7, 8]);
        var store = new AsyncBatchStore(source);
        using var stream = new ChunkMapStream(map, store, 64);
        stream.PlanBatchReads([(0, 1), (2, 1), (4, 0), (5, 3)]);
        byte[] value = new byte[1];
        await stream.ReadExactlyAsync(value);
        Assert.Equal(new[] { 0, 2, 3 }.Select(i => map.Slices[i].ElementHandle), Assert.Single(store.Batches));
        stream.Position = 3;
        await stream.ReadExactlyAsync(value);
        Assert.Equal(4, value[0]);
        Assert.Equal(map.Slices[1].ElementHandle, Assert.Single(store.Batches[1]));
        Assert.Throws<ArgumentOutOfRangeException>(() => stream.PlanBatchReads([(1, long.MaxValue)]));
    }

    [Fact]
    public async Task PrefetchedViewsAndTheirChildrenRejectSynchronousMisses()
    {
        var store = new TestChunkStore();
        var map = store.Map([1, 2], [3, 4], [5, 6]);
        using var root = new ChunkMapStream(map, store, 4, cacheBudgetBytes: 2);
        using var prefetched = root.CreatePrefetchedView();
        using var child = prefetched.CreateIndependentView();
        child.Position = 2;

        Assert.Throws<InvalidDataException>(() => prefetched.ReadByte());
        Assert.Throws<InvalidDataException>(() => child.ReadByte());
        Assert.Empty(store.Reads);
        Assert.Equal(0, prefetched.Position);
        Assert.Equal(2, child.Position);

        await child.WarmRangesAsync([(0, 2)], default);
        Assert.Equal(1, prefetched.ReadByte());
        byte[] buffer = new byte[2];
        await child.ReadExactlyAsync(buffer);
        Assert.Equal(new byte[] { 3, 4 }, buffer);
        Assert.Equal(2, store.Reads.Count);

        Assert.Throws<InvalidDataException>(() => prefetched.ReadByte());
        Assert.Equal(2, store.Reads.Count);
        using var ordinary = root.CreateIndependentView();
        Assert.Equal(1, ordinary.ReadByte());
        Assert.Equal(3, store.Reads.Count);
    }

    [Fact]
    public async Task IndependentViewsReusePendingBatchAndKeepSeparatePositionsAfterOwnerDisposal()
    {
        var source = new TestChunkStore();
        var map = source.Map([1, 2], [3, 4], [5, 6]);
        var entered = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var resume = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var store = new AsyncBatchStore(source)
        {
            BeforeRead = async ct =>
            {
                entered.TrySetResult();
                await resume.Task.WaitAsync(ct);
            },
        };
        using var root = new ChunkMapStream(map, store, 4);
        using var first = root.CreateIndependentView();
        using var second = root.CreateIndependentView();
        using var cancelled = root.CreateIndependentView();
        first.Position = 1;
        second.Position = 2;
        byte[] left = new byte[3], right = new byte[1];
        using var cancellation = new CancellationTokenSource();

        var loading = first.ReadAsync(left).AsTask();
        await entered.Task.WaitAsync(TimeSpan.FromSeconds(5));
        var waiting = second.ReadAsync(right).AsTask();
        var cancelledRead = cancelled.ReadAsync(new byte[1], cancellation.Token).AsTask();
        root.Dispose();
        cancellation.Cancel();
        try
        {
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => cancelledRead.WaitAsync(TimeSpan.FromSeconds(5)));
            Assert.Equal(0, cancelled.Position);
            Assert.False(waiting.IsCompleted);
        }
        finally { resume.TrySetResult(); }

        Assert.Equal(3, await loading);
        Assert.Equal(1, await waiting);
        Assert.Equal(new byte[] { 2, 3, 4 }, left);
        Assert.Equal(new byte[] { 3 }, right);
        Assert.Equal(4, first.Position);
        Assert.Equal(3, second.Position);
        Assert.Equal(map.Slices.Take(2).Select(slice => slice.ElementHandle), Assert.Single(store.Batches));
        Assert.Throws<ObjectDisposedException>(() => root.CreateIndependentView());
    }

    [Fact]
    public async Task ConcurrentReadersVerifyIndependentSlicesOfTheSameCachedElement()
    {
        var store = new TestChunkStore();
        byte[] chunk = new byte[128 * 1024];
        chunk[0] = 33;
        var original = store.Map(chunk, chunk, chunk);
        var map = new FileChunkMap(original.TotalLength,
            original.Slices.SetItem(2, original.Slices[2] with { DataSha256 = new string('0', 64) }));
        using var root = new ChunkMapStream(map, store, chunk.Length + 2);
        var start = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var reads = Enumerable.Range(0, 12).Select(async i =>
        {
            using var view = root.CreateIndependentView();
            int index = i % map.Slices.Length;
            view.Position = map.Slices[index].StartOffset;
            await start.Task;
            if (index == 2) Assert.Throws<StorageCorruptionException>(() => view.ReadByte());
            else Assert.Equal(33, view.ReadByte());
        }).ToArray();
        start.SetResult();
        await Task.WhenAll(reads).WaitAsync(TimeSpan.FromSeconds(10));
        Assert.Single(store.Reads);
        Assert.Equal(0, root.Position);
    }

    [Fact]
    public async Task WarmRangesOnlyBatchesIntersectedSlicesAndVerifiesEachAlias()
    {
        var source = new TestChunkStore();
        var original = source.Map([1, 2], [3, 4], [5, 6], [1, 2]);
        var store = new AsyncBatchStore(source);
        using var root = new ChunkMapStream(original, store, 4);
        root.Position = 3;
        await Assert.ThrowsAsync<ArgumentOutOfRangeException>(() =>
            root.WarmRangesAsync([(0, 1), (7, long.MaxValue)], default).AsTask());
        Assert.Empty(store.Batches);

        await root.WarmRangesAsync([(4, 1), (0, 2), (1, 1), (7, 1), (8, 0)], default);

        Assert.Equal(new[] { original.Slices[2].ElementHandle, original.Slices[0].ElementHandle },
            Assert.Single(store.Batches));
        Assert.Equal(3, root.Position);
        using var view = root.CreateIndependentView();
        Assert.Equal(1, view.ReadByte());
        Assert.Single(store.Batches);

        var corrupt = new FileChunkMap(original.TotalLength,
            original.Slices.SetItem(3, original.Slices[3] with { DataSha256 = original.Slices[1].DataSha256 }));
        using var invalid = new ChunkMapStream(corrupt, store, 4);
        await Assert.ThrowsAsync<StorageCorruptionException>(() =>
            invalid.WarmRangesAsync([(0, 1), (7, 1)], default).AsTask());
        Assert.Equal(original.Slices[0].ElementHandle, Assert.Single(store.Batches[1]));
    }

    [Fact]
    public async Task WarmRangesLimitsTheNumberAndTotalBytesOfBatchElements()
    {
        const int halfMiB = 512 * 1024;
        var source = new TestChunkStore();
        byte[][] chunks = Enumerable.Range(0, 65).Select(i => new[] { (byte)i }).ToArray();
        var map = source.Map([.. chunks, new byte[halfMiB], new byte[halfMiB + 1], new byte[2 * halfMiB]]);
        var store = new AsyncBatchStore(source);
        using var root = new ChunkMapStream(map, store, 2 * halfMiB + 2);

        await root.WarmRangesAsync(map.Slices.Select(slice => (slice.StartOffset, 1L)).ToArray(), default);

        Assert.Equal(new[] { 64, 2, 1, 1 }, store.Batches.Select(batch => batch.Length));
        Assert.All(store.Batches.Take(3), batch => Assert.True(batch.Sum(handle => handle.Length) <= 1024 * 1024));
        Assert.True(Assert.Single(store.Batches[^1]).Length > 1024 * 1024);
    }

    [Fact]
    public async Task CancelledLoadAndCorruptBatchAllowFreshVerifiedReads()
    {
        var source = new TestChunkStore();
        var map = source.Map([1], [2]);
        var store = new AsyncBatchStore(source) { BeforeRead = ct => Task.Delay(Timeout.Infinite, ct) };
        using var root = new ChunkMapStream(map, store, 3);
        using var view = root.CreateIndependentView();
        using var cancel = new CancellationTokenSource();
        var cancelled = root.ReadAsync(new byte[1], cancel.Token).AsTask();
        cancel.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => cancelled);
        Assert.Equal(0, root.Position);

        store.BeforeRead = null;
        var badKey = map.Slices[1].ElementHandle.Key;
        source.Data[badKey][0] ^= 0x80;
        var output = new byte[] { 9, 9 };
        await Assert.ThrowsAsync<StorageCorruptionException>(() => view.ReadAsync(output).AsTask());
        Assert.Equal(new byte[] { 9, 9 }, output);
        Assert.Equal(0, view.Position);
        source.Data[badKey][0] ^= 0x80;
        await root.ReadExactlyAsync(output);
        Assert.Equal(new byte[] { 1, 2 }, output);
        Assert.Equal(new[] { 1, 2, 2 }, store.Batches.Select(batch => batch.Length));
        Assert.Equal(1, await view.ReadAsync(output.AsMemory(0, 1)));
        Assert.Equal(3, store.Batches.Count);
    }

    [Fact]
    public async Task FullSliceOnlyBypassesHashForAMatchingPreparedHandle()
    {
        var store = new TestChunkStore();
        var slice = store.Map([1, 2]).Slices[0];
        var correct = new PreparedContent([1, 2]);
        var handle = correct.Handle;
        var map = new FileChunkMap(2, [slice with { ElementHandle = handle, OffsetInElement = 0 }]);
        using var corrupt = new ChunkMapStream(map, store, 4,
            new Dictionary<string, PreparedContent> { [handle.Key] = new([1, 3]) });
        using var corruptView = corrupt.CreateIndependentView();
        await Assert.ThrowsAsync<StorageCorruptionException>(() => corrupt.ReadAsync(new byte[2]).AsTask());
        Assert.Throws<StorageCorruptionException>(() => corruptView.ReadByte());
        using var root = new ChunkMapStream(map, store, 4,
            new Dictionary<string, PreparedContent> { [handle.Key] = correct });
        using var view = root.CreateIndependentView();
        Assert.Equal(1, view.ReadByte());
        Assert.Equal(1, root.ReadByte());
        Assert.Equal(2, view.ReadByte());
        Assert.Empty(store.Reads);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task FullSliceRequiresBothVerifiedContentAndMatchingLeafDigest(bool corruptContent)
    {
        var store = new TestChunkStore();
        var slice = store.Map([1, 2]).Slices[0];
        var handle = new ContentHandle(slice.DataSha256, 2, slice.DataSha256);
        store.Data.Add(handle.Key, corruptContent ? [1, 3] : [1, 2]);
        var map = new FileChunkMap(2, [slice with
        {
            ElementHandle = handle, OffsetInElement = 0,
            DataSha256 = corruptContent ? handle.Sha256 : new string('0', 64),
        }]);
        using var root = new ChunkMapStream(map, store, 2);
        using var view = root.CreateIndependentView();
        byte[] output = [9, 9];
        await Assert.ThrowsAsync<StorageCorruptionException>(() => root.ReadAsync(output).AsTask());
        Assert.Throws<StorageCorruptionException>(() => view.ReadByte());
        Assert.Equal(new byte[] { 9, 9 }, output);
        Assert.Equal(corruptContent ? 2 : 1, store.Reads.Count);
    }

    [Theory]
    [InlineData("element hash")]
    [InlineData("slice hash")]
    [InlineData("truncated")]
    [InlineData("oversized")]
    public async Task CorruptElementsOrLeafMetadataNeverProduceBytesEvenAfterRetry(string error)
    {
        var store = new TestChunkStore();
        var map = store.Map([11, 12], [21, 22]);
        var second = map.Slices[1];
        var key = second.ElementHandle.Key;
        switch (error)
        {
            case "element hash": store.Data[key][0] ^= 0x80; break; // Outside the leaf, inside the element.
            case "slice hash":
                map = new(map.TotalLength, [map.Slices[0], second with { DataSha256 = new string('0', 64) }]);
                break;
            case "truncated": store.Data[key] = store.Data[key][..^1]; break;
            case "oversized": store.Data[key] = [.. store.Data[key], 1]; break;
        }
        await using var stream = new ChunkMapStream(map, store, 16);
        Assert.Equal(11, stream.ReadByte());
        Assert.Single(store.Reads);
        stream.Position = 2;
        byte[] output = [0xAA];
        await Assert.ThrowsAsync<StorageCorruptionException>(() => stream.ReadAsync(output).AsTask());
        Assert.Throws<StorageCorruptionException>(() => stream.ReadByte());
        Assert.Equal(2, stream.Position);
        Assert.Equal(0xAA, output[0]);
    }

    [Fact]
    public void RejectsGapsConflictingAliasesAndOutOfBoundsElementSlices()
    {
        var store = new TestChunkStore();
        var a = store.Map([1]).Slices[0];
        Assert.Throws<StorageCorruptionException>(() => new FileChunkMap(2, [a, a]));
        Assert.Throws<StorageCorruptionException>(() => new FileChunkMap(2, [a, a with { StartOffset = 2 }]));
        Assert.Throws<StorageCorruptionException>(() => new FileChunkMap(1, [a with { OffsetInElement = int.MaxValue }]));
        Assert.Throws<StorageCorruptionException>(() => new FileChunkMap(2, [a, a with
        {
            StartOffset = 1, ElementHandle = a.ElementHandle with { Sha256 = new string('0', 64) }
        }]));
        Assert.Empty(store.Reads);
    }

    private sealed class AsyncBatchStore(TestChunkStore source) : IContentStore, IContentBatchReader
    {
        internal List<ContentHandle[]> Batches { get; } = [];
        internal Func<CancellationToken, Task>? BeforeRead { get; set; }
        public bool Durable => false;
        public bool Shared => false;

        public async ValueTask<IReadOnlyDictionary<string, byte[]>> ReadManyAsync(
            IReadOnlyCollection<ContentHandle> handles, CancellationToken ct = default)
        {
            Batches.Add(handles.ToArray());
            if (BeforeRead is { } before) await before(ct);
            await Task.Yield();
            return handles.ToDictionary(handle => handle.Key, handle => source.Data[handle.Key].ToArray());
        }

        public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken ct = default) =>
            throw new NotSupportedException();

        public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken ct = default) =>
            throw new NotSupportedException();
    }
}

// Include framing around each leaf to exercise the two distinct integrity checks.
internal sealed class TestChunkStore : IContentStore
{
    internal Dictionary<string, byte[]> Data { get; } = new();
    internal List<ContentHandle> Reads { get; } = [];
    public bool Durable => false;
    public bool Shared => false;

    internal FileChunkMap Map(params byte[][] chunks)
    {
        var slices = new List<FileChunkSlice>();
        long offset = 0;
        foreach (var chunk in chunks)
        {
            byte[] element = [0xAA, .. chunk, 0xBB];
            var key = Digest(element);
            Data.TryAdd(key, element);
            var id = new ExtendedId((uint)slices.Count, Guid.Empty);
            slices.Add(new(offset, chunk.Length, new(key, element.Length, key), 1, Digest(chunk), id, id));
            offset += chunk.Length;
        }
        return new FileChunkMap(offset, [.. slices]);

        static string Digest(byte[] bytes) => Convert.ToHexStringLower(SHA256.HashData(bytes));
    }

    public ValueTask<ContentHandle> WriteAsync(Stream source, CancellationToken ct = default) =>
        throw new NotSupportedException();

    public ValueTask<Stream> OpenReadAsync(ContentHandle handle, CancellationToken ct = default)
    {
        ct.ThrowIfCancellationRequested();
        Reads.Add(handle);
        return ValueTask.FromResult<Stream>(new MemoryStream(Data[handle.Key], writable: false));
    }
}
