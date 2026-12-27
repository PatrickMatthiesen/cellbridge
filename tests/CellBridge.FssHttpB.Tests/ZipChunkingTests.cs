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
