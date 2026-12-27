using CellBridge.AspNetCore;

namespace CellBridge.FssHttp.Tests;

public sealed class ProtocolRequestBodyTests
{
    [Theory]
    [InlineData(0)]
    [InlineData(127)]
    [InlineData(65535)]
    [InlineData(65536)]
    [InlineData(65537)]
    [InlineData(262144)]
    [InlineData(262145)]
    [InlineData(393216)]
    public async Task ShortReadsReturnOwnedBytesAndRejectTheFirstByteOverTheLimit(int length)
    {
        var bytes = new byte[length];
        new Random(42).NextBytes(bytes);
        using var source = new ShortReads(bytes);
        var body = await ProtocolRequestBody.ReadAsync(source, length, CancellationToken.None);
        using var over = new ShortReads([.. bytes, 42, 43]);
        await Assert.ThrowsAsync<ProtocolRequestBody.RequestBodyLimitException>(() =>
            ProtocolRequestBody.ReadAsync(over, length, CancellationToken.None));
        Assert.Equal(length + 1, over.Position);
        Assert.Equal(bytes, body);
    }

    [Fact]
    public async Task SmallBodiesDoNotReserveAFullReadBufferPerRequest()
    {
        using var source = new MemoryStream(new byte[512]);
        await ProtocolRequestBody.ReadAsync(source, int.MaxValue, CancellationToken.None);
        source.Position = 0;
        var before = GC.GetAllocatedBytesForCurrentThread();
        var body = await ProtocolRequestBody.ReadAsync(source, int.MaxValue, CancellationToken.None);
        var allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.Equal(512, body.Length);
        Assert.InRange(allocated, 0, 16384);
    }

    private sealed class ShortReads(byte[] bytes) : MemoryStream(bytes, writable: false)
    {
        public override bool CanSeek => false;
        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default) =>
            base.ReadAsync(buffer[..Math.Min(buffer.Length, 509)], cancellationToken);
    }
}
