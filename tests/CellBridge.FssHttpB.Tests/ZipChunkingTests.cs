using System.IO.Compression;
using System.Security.Cryptography;

namespace CellBridge.FssHttpB.Tests;

public sealed class ZipChunkingTests
{
    [Theory]
    [InlineData("word/media/photo.png")]
    [InlineData("assets/picture.bin")]
    public void IsolatesSmallMediaAndDirectoryWhileCoalescingAdjacentXml(string picture)
    {
        using var output = new MemoryStream();
        int start, end, directory;
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
        {
            Write("[Content_Types].xml");
            Write("word/document.xml");
            start = (int)output.Position;
            Write(picture);
            end = (int)output.Position;
            Write("word/_rels/document.xml.rels");
            directory = (int)output.Position;
            void Write(string name)
            {
                using var part = zip.CreateEntry(name, CompressionLevel.NoCompression).Open();
                part.Write("small part"u8);
            }
        }
        byte[] bytes = output.ToArray();
        var plan = ZipChunking.PlanChunks(bytes);
        Assert.Equal([(0, start), (start, end - start), (end, directory - end), (directory, bytes.Length - directory)], plan);
        AssertGraph(bytes, plan);
    }

    [Fact]
    public void RepeatedChunksRetainOrderAndShareOneObjectGroup()
    {
        byte[] bytes = "abcd1234abcd"u8.ToArray();
        var plan = ZipChunking.PlanChunks(bytes, maxChunkSize: 4);
        Assert.Equal([(0, 4), (4, 4), (8, 4)], plan);
        Assert.Equal(3, AssertGraph(bytes, plan, 4));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(32)]
    [InlineData(8 * 1024 * 1024)]
    public async Task SeekableGraphPreservesWirePayloadsWithBoundedReadsAndAllocations(int mediaBytes)
    {
        byte[] bytes;
        if (mediaBytes == 0)
            bytes = "opaque"u8.ToArray();
        else
        {
            var media = new byte[mediaBytes];
            new Random(17).NextBytes(media);
            using var output = new MemoryStream();
            using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
            {
                using (var xml = zip.CreateEntry("word/document.xml").Open()) xml.Write("<document/>"u8);
                using var picture = zip.CreateEntry("word/media/picture.bin", CompressionLevel.NoCompression).Open();
                picture.Write(media);
                zip.Comment = "Preserve the ZIP comment and the central directory chunk.";
            }
            bytes = output.ToArray();
        }

        var identity = RetentionAndKnowledgeTests.Identity(Guid.NewGuid());
        var expected = FileContentPartitionBuilder.BuildChunkedQueryChangesResponse(1, bytes, identity, 1);
        using var source = new BoundedReadStream(bytes);
        var boundaries = ZipChunking.FindBoundaries(bytes);
        long startAllocated = GC.GetAllocatedBytesForCurrentThread();
        var pending = FileContentPartitionBuilder.BuildChunkedQueryChangesResponseAsync(1, source, identity, 1, boundaries, default);
        // The memory-backed reads complete synchronously, so measure the same thread.
        long allocated = GC.GetAllocatedBytesForCurrentThread() - startAllocated;
        Assert.True(pending.IsCompletedSuccessfully);
        var result = await pending;
        if (mediaBytes >= FsshttpdChunker.DefaultChunkSize)
            Assert.True(allocated < bytes.LongLength + 2 * FsshttpdChunker.DefaultChunkSize,
                $"Graph construction allocated {allocated:N0} bytes for a {bytes.Length:N0}-byte file.");

        var actual = result.DataElementPackage!.DataElements;
        Assert.Equal(expected.DataElementPackage!.DataElements.Count, actual.Count);
        foreach (var (before, after) in expected.DataElementPackage.DataElements.Zip(actual))
        {
            Assert.Equal(before.DataElementType, after.DataElementType);
            Assert.Equal(before.DataElementExtendedGuid, after.DataElementExtendedGuid);
            Assert.Equal(before.SerialNumber, after.SerialNumber);
            Assert.Equal(before.Data, after.Data);
        }
        Assert.Equal(bytes, PartitionGraphSnapshot.Create(actual, identity.ObjectDataBlobGuid).Materialize());
    }

    private sealed class BoundedReadStream(byte[] bytes) : Stream
    {
        private readonly MemoryStream _source = new(bytes, writable: false);

        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => _source.Length;
        public override long Position { get => _source.Position; set => _source.Position = value; }
        public override long Seek(long offset, SeekOrigin origin) => _source.Seek(offset, origin);

        public override int Read(Span<byte> buffer) =>
            throw new InvalidOperationException("Validated ZIP metadata must not be read synchronously.");

        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            Assert.InRange(buffer.Length, 0, FsshttpdChunker.DefaultChunkSize);
            return ValueTask.FromResult(_source.Read(buffer.Span[..Math.Min(buffer.Length, 128 * 1024)]));
        }

        public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));
        public override void Flush() => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        protected override void Dispose(bool disposing)
        {
            if (disposing) _source.Dispose();
            base.Dispose(disposing);
        }
    }

    private static int AssertGraph(byte[] bytes, IReadOnlyList<(int Offset, int Length)> plan,
        int maxChunkSize = FsshttpdChunker.DefaultChunkSize)
    {
        var identity = RetentionAndKnowledgeTests.Identity(Guid.NewGuid());
        var response = FileContentPartitionBuilder.BuildChunkedQueryChangesResponse(1, bytes, identity, 1, maxChunkSize);
        var elements = response.DataElementPackage!.DataElements;
        Assert.Equal(elements.Count, elements.Select(e => e.SerialNumber).Distinct().Count());
        var graph = PartitionGraphSnapshot.Create(elements, identity.ObjectDataBlobGuid);
        Assert.Equal(bytes, graph.Materialize());
        string expected = ChunkTreeDigest.Compute(plan.Select(chunk =>
            (chunk.Length, Convert.ToHexStringLower(SHA256.HashData(bytes.AsSpan(chunk.Offset, chunk.Length))))));
        Assert.Equal((bytes.LongLength, expected), graph.GetPackageDigest(bytes.Length));
        return elements.Count(e => e.DataElementType == DataElementType.ObjectGroupDataElementData);
    }
}
