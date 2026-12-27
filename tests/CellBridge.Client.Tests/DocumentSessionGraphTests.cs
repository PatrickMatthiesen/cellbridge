using System.Security.Cryptography;
using CellBridge.FssHttpB;

namespace CellBridge.Client.Tests;

public sealed class DocumentSessionGraphTests
{
    [Fact]
    public void SaveKeepsRepeatedChunkReferencesAndOwnsTheSubmittedBytes()
    {
        var indexId = new ExGuid(1, Guid.NewGuid());
        var index = StorageManifestBuilder.BuildStorageIndexDataElement(indexId, new(indexId.Guid, 1));
        var pages = new DocumentSessionGraph.QueryPages(null, long.MaxValue);
        pages.Stage([index]);
        var session = pages.Complete(indexId, ClientKnowledge.FromElements([index]));

        int chunkSize = FsshttpdChunker.DefaultChunkSize;
        var first = new byte[chunkSize];
        var second = new byte[chunkSize];
        var random = new Random(42);
        random.NextBytes(first);
        random.NextBytes(second);
        byte[] package = [.. first, .. second, .. first];
        var (request, digest) = session.CreateSave(new CellId(new(2, indexId.Guid), new(3, indexId.Guid)), package, long.MaxValue);
        Assert.Equal(ChunkTreeDigest.Compute(new[] { first, second, first }.Select(chunk =>
            (chunk.Length, Convert.ToHexStringLower(SHA256.HashData(chunk))))), digest);
        Array.Clear(package);

        var elements = request.DataElementPackage!.DataElements;
        Assert.Equal(3, elements.Count(element => element.DataElementType == DataElementType.ObjectGroupDataElementData));
        var graph = ObjectGroupGraph.FromDataElements(elements);
        var root = Assert.Single(graph.Objects.Values, item => item.PayloadKind == ObjectGroupPayloadKind.IntermediateNode);
        var leaves = root.ObjectReferences;
        Assert.Equal(3, leaves.Count);
        Assert.Equal(leaves[0], leaves[2]);
        Assert.NotEqual(leaves[0], leaves[1]);
        Assert.Equal(SHA1.HashData(first), graph.Objects[leaves[0]].Node!.Signature);
        Assert.Equal(SHA1.HashData(second), graph.Objects[leaves[1]].Node!.Signature);
        byte[] materialized = graph.Materialize(root.ObjectGuid);
        Assert.Equal(package.Length, materialized.Length);
        Assert.True(materialized.AsSpan(0, chunkSize).SequenceEqual(first));
        Assert.True(materialized.AsSpan(chunkSize, chunkSize).SequenceEqual(second));
        Assert.True(materialized.AsSpan(chunkSize * 2, chunkSize).SequenceEqual(first));
    }
}
