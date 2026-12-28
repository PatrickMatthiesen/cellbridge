using System.Buffers.Binary;
using System.Text;
using CellBridge.FssHttpB;

namespace CellBridge.FssHttpB.Tests;

public sealed class OneNoteOnlineFactoryTests
{
    [Theory]
    [InlineData(FsshttpbSerializationProfile.Current)]
    [InlineData(FsshttpbSerializationProfile.SharePoint13_11)]
    public void EmptySectionHasTheStandardHeaderAndSectionRoots(FsshttpbSerializationProfile profile)
    {
        var file = new Guid("00112233-4455-6677-8899-aabbccddeeff");
        var toc = new Guid("fedcba98-7654-3210-fedc-ba9876543210");
        var graph = OneNoteOnlineFactory.CreateSection("Example.one", file, toc);
        var store = RoundTrip(graph, profile);

        Assert.Equal(OneNoteOnlineKind.Section, store.Kind);
        // The name CRC is the MS-ONESTORE 3.1 example, independent of the factory.
        Assert.Equal(new OneNoteOnlineHeader(file, toc, 0x2A, 0xCEBE8422), store.Header);
        Assert.Equal(store.DataCell, Assert.Single(store.DataCells));
        Assert.Equal(2, graph.Cells.Count);

        var headerCell = Assert.Single(graph.Roots, root => root.Root.Guid == new Guid("1A5A319C-C26B-41AA-B9C5-9BD8C44E07D4")).Cell;
        Assert.Equal(new ExGuid(1, new Guid("111E4CF3-7FEF-4087-AF6A-B9544ACD334D")), headerCell.ShortId);
        var headerRevision = graph.GetCurrentRevision(headerCell);
        Assert.Equal(new ExGuid(0xCEBE8408, new Guid("0BFBE584-C366-1C57-DF86-78DB89E3F6E6")), headerRevision);
        var headerManifest = graph.ReadRevisionMetadata(headerRevision);
        Assert.Equal(new ExGuid(0x4EBE8408, new Guid("2DBBC875-ABA1-5F97-7CFA-7C6299EB6528")),
            Assert.Single(headerManifest.ObjectGroups));
        Assert.True(headerManifest.BaseRevision.IsNull);
        Assert.Equal(1UL, Assert.Single(graph.GetObjects(headerCell)).Declaration.PartitionId);

        var dataManifest = graph.ReadRevisionMetadata(graph.GetCurrentRevision(store.DataCell));
        Assert.True(dataManifest.BaseRevision.IsNull);
        Assert.Equal(new uint[] { 1, 2 }, dataManifest.Roots.Select(root => root.Root.Value));
        var node = AssertNode(store, store.ContentRoot, 0x00060007);
        var properties = ReadProperties(store, node);
        Assert.Empty(node.ObjectReferences);
        Assert.Empty(node.CellReferences);
        Assert.Contains(0x24001C20u, properties.Keys);
        Assert.NotEqual(Guid.Empty, new Guid(properties[0x1C001C30].Span));
        Assert.True(DateTime.FromFileTimeUtc(BinaryPrimitives.ReadInt64LittleEndian(properties[0x18001C65].Span)).Year >= 2020);

        var metadata = AssertNode(store, dataManifest.Roots[1].Object, 0x00020031);
        var metadataProperties = ReadProperties(store, metadata);
        Assert.Equal(0x28u, ReadUInt32(metadataProperties, 0x14001D82));
        Assert.Equal(0x28u, ReadUInt32(metadataProperties, 0x1400348B));
        Assert.Equal(uint.MaxValue, ReadUInt32(metadataProperties, 0x14001CBE));
        Assert.Equal(4, graph.GetObjects(store.DataCell).Count);
    }

    [Fact]
    public void TocListsNamedSectionsInOrderAndMatchesTheirFileIdentities()
    {
        var notebookId = Guid.NewGuid();
        var firstId = Guid.NewGuid();
        var secondId = Guid.NewGuid();
        var first = OneNoteOnlineStore.Read(OneNoteOnlineFactory.CreateSection("Øvelser.one", firstId, notebookId));
        var second = OneNoteOnlineStore.Read(OneNoteOnlineFactory.CreateSection("Notes.one", secondId, notebookId));
        var graph = OneNoteOnlineFactory.CreateTableOfContents("Notebook.onetoc2",
            [new("Øvelser.one", firstId), new("Notes.one", secondId)], notebookId);
        var toc = RoundTrip(graph, FsshttpbSerializationProfile.Current);

        Assert.Equal(OneNoteOnlineKind.TableOfContents, toc.Kind);
        Assert.Equal(new OneNoteOnlineHeader(notebookId, Guid.Empty, 0x1B, 0x037EFAF6), toc.Header);
        Assert.Equal(0x5351A74Au, first.Header.NameCrc);
        Assert.Equal(toc.Header.FileId, first.Header.AncestorFileId);
        Assert.Equal(toc.Header.FileId, second.Header.AncestorFileId);
        Assert.Single(toc.DataCells);
        Assert.Single(graph.ReadRevisionMetadata(graph.GetCurrentRevision(toc.DataCell)).Roots);

        var root = AssertNode(toc, toc.ContentRoot, 0x00020001);
        Assert.Contains(0x24001CF6u, ReadProperties(toc, root).Keys);
        Assert.Equal(2, root.ObjectReferences.Count);
        Assert.Empty(root.CellReferences);
        var entries = root.ObjectReferences.Select(id => ReadProperties(toc, AssertNode(toc, id, 0x00020001))).ToArray();
        Assert.Equal(new[] { "Øvelser.one\0", "Notes.one\0" },
            entries.Select(p => Encoding.Unicode.GetString(p[0x1C001D6B].Span)));
        Assert.Equal(new[] { first.Header.FileId, second.Header.FileId }, entries.Select(p => new Guid(p[0x1C001D94].Span)));
        Assert.Equal(new uint[] { 1, 2 }, entries.Select(p => ReadUInt32(p, 0x14001CB9)));
        Assert.Equal(0x101u, BinaryPrimitives.ReadUInt32LittleEndian(root.Content.AsSpan(4, 4)));
        Assert.Equal(0x201u, BinaryPrimitives.ReadUInt32LittleEndian(root.Content.AsSpan(8, 4)));
    }

    [Fact]
    public void FreshGraphsHaveIndependentIdentitiesAndAnEmptyTocHasNoChildren()
    {
        var first = OneNoteOnlineFactory.CreateTableOfContents("Notebook.onetoc2");
        var second = OneNoteOnlineFactory.CreateTableOfContents("Notebook.onetoc2");
        var firstStore = RoundTrip(first, FsshttpbSerializationProfile.SharePoint13_11);
        var secondStore = OneNoteOnlineStore.Read(second);
        Assert.NotEqual(Guid.Empty, firstStore.Header.FileId);
        Assert.NotEqual(firstStore.Header.FileId, secondStore.Header.FileId);
        Assert.NotEqual(firstStore.DataCell, secondStore.DataCell);
        Assert.NotEqual(firstStore.ContentRoot, secondStore.ContentRoot);
        Assert.Empty(first.Elements.Select(e => e.DataElementExtendedGuid).Intersect(second.Elements.Select(e => e.DataElementExtendedGuid)));
        Assert.Empty(AssertNode(firstStore, firstStore.ContentRoot, 0x00020001).ObjectReferences);
        Assert.Equal(2, first.GetObjects(firstStore.DataCell).Count);
    }

    [Theory]
    [InlineData("Notes")]
    [InlineData("Folder/Notes.one")]
    [InlineData("Folder\\Notes.one")]
    [InlineData("Notes\0.one")]
    [InlineData(".one")]
    public void RejectsInvalidSectionNames(string name) =>
        Assert.Throws<ArgumentException>(() => OneNoteOnlineFactory.CreateSection(name));

    [Fact]
    public void RejectsAmbiguousTocEntries()
    {
        var id = Guid.NewGuid();
        Assert.Throws<ArgumentException>(() => OneNoteOnlineFactory.CreateTableOfContents("Book.onetoc2",
            [new("Notes.one", id), new("notes.one", Guid.NewGuid())]));
        Assert.Throws<ArgumentException>(() => OneNoteOnlineFactory.CreateTableOfContents("Book.onetoc2",
            [new("Notes.one", id), new("Other.one", id)]));
        Assert.Throws<ArgumentException>(() => OneNoteOnlineFactory.CreateTableOfContents("Book.onetoc2",
            [new("Notes.one", Guid.Empty)]));
        Assert.Throws<ArgumentException>(() => OneNoteOnlineFactory.CreateSection("Notes.one", Guid.Empty));
    }

    private static OneNoteOnlineStore RoundTrip(GenericPartitionGraphSnapshot graph, FsshttpbSerializationProfile profile)
    {
        var writer = new BinaryWriterEx();
        new DataElementPackage { DataElements = graph.Elements.ToList() }.Serialize(writer, profile);
        var reader = new BinaryReaderEx(writer.ToArray());
        var package = DataElementPackage.Deserialize(reader);
        Assert.Equal(0, reader.Remaining);
        var copy = GenericPartitionGraphSnapshot.Create(package.DataElements, graph.StorageIndex);
        Assert.Equal(8, copy.ElementCount);
        Assert.Equal(copy.ElementCount, copy.RequiredElements.Count);
        var index = Assert.Single(package.DataElements, e => e.DataElementType == DataElementType.StorageIndexDataElementData);
        Assert.Equal(5, StorageIndexPatch.Read(index).Count);
        Assert.Equal(graph.Elements.Select(e => e.DataElementExtendedGuid), copy.Elements.Select(e => e.DataElementExtendedGuid));
        return OneNoteOnlineStore.Read(copy, OneNoteOnlineReadProfile.Standard);
    }

    private static ObjectGroupObject AssertNode(OneNoteOnlineStore store, ExGuid id, uint jcid)
    {
        var partitions = store.Graph.GetObjectPartitions(store.DataCell, id).ToArray();
        Assert.Equal(new ulong[] { 4, 1 }, partitions.Select(p => p.Declaration.PartitionId));
        Assert.Equal(jcid, BinaryPrimitives.ReadUInt32LittleEndian(partitions[0].Content));
        Assert.All(partitions, partition => Assert.Null(partition.Declaration.BlobReference));
        return partitions[1];
    }

    private static Dictionary<uint, ReadOnlyMemory<byte>> ReadProperties(OneNoteOnlineStore store, ObjectGroupObject obj)
    {
        int budget = 32;
        var properties = new Dictionary<uint, ReadOnlyMemory<byte>>();
        OneNotePropertySet.Validate(obj, store.DataCell, store.DataCell.LongId, ref budget, properties);
        return properties;
    }

    private static uint ReadUInt32(Dictionary<uint, ReadOnlyMemory<byte>> properties, uint id) =>
        BinaryPrimitives.ReadUInt32LittleEndian(properties[id].Span);
}
