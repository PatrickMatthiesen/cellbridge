using CellBridge.AspNetCore;

namespace CellBridge.FssHttp.Tests;

public sealed class OcsPartBufferTests
{
    [Fact]
    public void Generated_pages_keep_small_parts_compact_and_bound_large_part_page_count()
    {
        var budget = new OcsBlobBudget();
        using var small = new OcsPartBuffer(budget);
        small.Write(new byte[73]);
        using var smallBlob = small.Finish().Blob;
        Assert.Single(smallBlob.Blocks);
        Assert.InRange(smallBlob.ReservedBytes, 73, 256);

        byte[] content = new byte[OcsPartBuffer.Limit];
        new Random(1).NextBytes(content);
        using var large = new OcsPartBuffer(budget);
        for (int offset = 0; offset < content.Length; offset += 997)
            large.Write(content.AsSpan(offset, Math.Min(997, content.Length - offset)));
        using var largeBlob = large.Finish().Blob;
        Assert.InRange(largeBlob.Blocks.Count, 64, 71);
        Assert.InRange(largeBlob.ReservedBytes, content.Length, content.Length + 16 * 1024);
        using var exact = new OcsBlob(largeBlob.Id, content.Length, budget);
        exact.Append(content);
        Assert.True(largeBlob.SameBytes(exact));
        Assert.True(exact.SameBytes(largeBlob));

        using var reader = largeBlob.OpenRead();
        foreach (int boundary in new[] { 256, 512, 1024, 4096, 16384, 32768 })
        {
            reader.Position = boundary - 1;
            var bytes = new byte[3];
            reader.ReadExactly(bytes);
            Assert.Equal(content.AsSpan(boundary - 1, bytes.Length).ToArray(), bytes);
        }
    }
}
