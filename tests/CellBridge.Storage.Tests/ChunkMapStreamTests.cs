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
