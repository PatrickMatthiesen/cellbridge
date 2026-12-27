using CellBridge.Tests;

namespace CellBridge.FssHttpB.Tests;

public sealed class FileDataNodeGraphTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SeparatelyGroupedLeafDataRemainsOpaque(bool canonical)
    {
        byte[] raw = WriteLeaf([1], canonical);
        var leaf = GraphFixture.Id(1);
        var data = GraphFixture.Id(2);
        DataElement[] groups =
        [
            Group(11, new FileObjectGroupSerializer.FileObject(leaf, WriteLeaf(raw, canonical), [data])),
            Group(12, new FileObjectGroupSerializer.FileObject(data, raw, [])),
        ];

        var graph = ObjectGroupGraph.FromDataElements(groups);
        Assert.Equal(ObjectGroupPayloadKind.LeafNode, graph.Objects[leaf].PayloadKind);
        Assert.Equal(ObjectGroupPayloadKind.Raw, graph.Objects[data].PayloadKind);
        Assert.Equal(raw, graph.Materialize(leaf));
        Assert.Equal(raw, ResolvedFileGraph.Create(groups.SelectMany(group =>
            ObjectGroupDataElement.ParseOpaque(group).Objects), leaf).Materialize());
    }

    [Fact]
    public void ALeafDataReferenceDoesNotMaskAStructuralReferenceToTheSameObject()
    {
        byte[] malformed = [0x04, 0x61, 0x94, 0xEA];
        var root = GraphFixture.Id(1);
        var leaf = GraphFixture.Id(2);
        var data = GraphFixture.Id(3);
        var group = Group(11,
            new(root, FsshttpdNodeSerializer.SerializeSimpleRoot((ulong)(malformed.Length * 2)), [leaf, data]),
            new(leaf, WriteLeaf(malformed, canonical: false), [data]),
            new(data, malformed, []));
        var graph = ObjectGroupGraph.FromDataElements([group]);
        Assert.Equal(malformed, graph.Materialize(leaf));
        Assert.Throws<InvalidDataException>(() => graph.Materialize(root));
    }

    private static byte[] WriteLeaf(byte[] content, bool canonical)
    {
        var chunk = Assert.Single(FsshttpdChunker.Chunk(content));
        return canonical ? FsshttpdNodeSerializer.SerializeLeaf(chunk) : FsshttpdNodeSerializer.SerializeLegacyLeaf(chunk);
    }

    private static DataElement Group(uint id, params FileObjectGroupSerializer.FileObject[] objects) =>
        new(DataElementType.ObjectGroupDataElementData, GraphFixture.Id(id), SerialNumber.Null)
        {
            Data = FileObjectGroupSerializer.Serialize(objects),
        };
}
