using CellBridge.Storage.Abstractions;
using CellBridge.Storage.InMemory;

namespace CellBridge.Client.Tests;

public sealed class CompositePackageStreamTests
{
    [Fact]
    public async Task MixedRangesAndLiteralsHaveIndependentReadCursorsWithoutExposingTheBackingBuffer()
    {
        var parent = await ParentAsync();
        parent.Position = 3;
        using var edit = new CompositePackageStream(parent, [
            ZipSegment.FromBytes("A"u8.ToArray()), ZipSegment.FromParent(4, 2),
            ZipSegment.FromBytes("BC"u8.ToArray()), ZipSegment.FromParent(0, 3),
        ], 8, null);
        Assert.Equal(3, parent.Position);
        Assert.Equal(new[] { (4L, 2L), (0L, 2L) }, edit.ParentRanges(1, 6));
        Assert.Equal(new[] { (5L, 1L), (0L, 1L) }, edit.ParentRanges(2, 4));
        Assert.Empty(edit.ParentRanges(3, 2));
        Assert.Equal(3, edit.TailProbeLength);
        Assert.Equal(0, edit.Position);
        parent.Dispose();
        Assert.False(edit.CanWrite);
        Assert.False(edit.TryGetBuffer(out _));
        Assert.Throws<UnauthorizedAccessException>(() => edit.GetBuffer());
        Assert.Throws<NotSupportedException>(() => edit.WriteByte(0));
        Assert.Throws<NotSupportedException>(() => edit.SetLength(0));
        Assert.Throws<IOException>(() => edit.Seek(-9, SeekOrigin.End));

        var expected = "A45BC012"u8.ToArray();
        Assert.Equal((int)'A', edit.ReadByte());
        Assert.Equal(expected, edit.ToArray());
        using var full = new MemoryStream();
        edit.WriteTo(full);
        Assert.Equal(expected, full.ToArray());
        Assert.Equal(1, edit.Position);
        using var view = edit.CreateIndependentView();
        byte[] buffer = new byte[7];
        Assert.Equal(6, await edit.ReadAsync(buffer, 1, 6));
        Assert.Equal(expected[1..7], buffer[1..]);
        Assert.Equal(7, edit.Position);
        Assert.Equal(0, view.Position);
        view.Seek(3, SeekOrigin.Current);
        using var suffix = new MemoryStream();
        await view.CopyToAsync(suffix, 2);
        Assert.Equal(expected[3..], suffix.ToArray());
        Assert.Equal(-1, view.ReadByte());
        Assert.Equal(2, edit.Seek(-6, SeekOrigin.End));
        Assert.Equal(6, edit.Read(buffer));
        Assert.Equal(expected[2..], buffer[..6]);
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => edit.ReadAsync(buffer, new CancellationToken(true)).AsTask());
        edit.Dispose();
        Assert.Throws<ObjectDisposedException>(() => edit.CreateIndependentView());
        Assert.Throws<ObjectDisposedException>(() => edit.ReadByte());
        Assert.Equal(expected, view.ToArray());
    }

    [Fact]
    public async Task EditRejectsIncorrectLengthsAndRangesBeforeOpeningContent()
    {
        using var parent = await ParentAsync();
        foreach (var segment in new[] { ZipSegment.FromParent(4, 3), ZipSegment.FromParent(-1, 3),
                     ZipSegment.FromParent(long.MaxValue, 3), new ZipSegment(false, 0, 3, new byte[2]), ZipSegment.FromBytes(ReadOnlyMemory<byte>.Empty) })
            Assert.Throws<InvalidDataException>(() => new CompositePackageStream(parent, [segment], segment.Length, null));
        Assert.Throws<InvalidDataException>(() => new CompositePackageStream(parent, [ZipSegment.FromParent(1, 2)], 3, null));
    }

    private static async Task<ChunkMapStream> ParentAsync()
    {
        var content = new InMemoryContentStore();
        using var bytes = new MemoryStream("012345"u8.ToArray());
        var handle = await content.WriteAsync(bytes);
        var id = new ExtendedId(1, Guid.NewGuid());
        return new ChunkMapStream(new FileChunkMap(6, [new(0, 6, handle, 0, handle.Sha256, id, id)]), content, 6);
    }
}
