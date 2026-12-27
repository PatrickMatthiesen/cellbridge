using System.Text;
using CellBridge.FssHttpB;
using static CellBridge.Tests.GraphFixture;

namespace CellBridge.FssHttpB.Tests;

public sealed class OneNoteOnlineChangesTests
{
    private static readonly Guid Roles = new("4A3717F8-1C14-49E7-9526-81D942DE1741");

    [Fact]
    public void AddsAPageInTwoCompletePutsThenEditsItsText()
    {
        var fixture = new SectionEdit();
        var before = fixture.Before.Graph;
        var initialMapping = ReadMappings(before).Single(mapping => fixture.Before.DataCell.Equals(mapping.Cell));
        var alias = Cell(NewId(), fixture.SectionBase);
        var aliasSerial = alias.SerialNumber;
        var expectation = initialMapping with { Target = alias.DataElementExtendedGuid, Serial = Mapping(NewId()) };
        var (addLink, linkUpload) = Upload([fixture.SectionMapping, fixture.SectionRevisionMapping], [expectation],
            fixture.SectionRevision, fixture.SectionGroup, fixture.SectionHead, alias);

        var link = ApplyWire(before, addLink, linkUpload);
        var online = OneNoteOnlineStore.Read(link, OneNoteOnlineReadProfile.OneDrive);
        Assert.Equal(fixture.Page, Assert.Single(online.PendingCells));
        Assert.Throws<InvalidDataException>(() => GenericPartitionGraphSnapshot.Create(link.Elements, link.StorageIndex));
        Assert.Equal(fixture.Before.Header, online.Header);
        Assert.NotEqual(before.StorageIndex, link.StorageIndex);
        Assert.NotEqual(addLink.StorageIndex, link.StorageIndex);
        Assert.DoesNotContain(link.Elements, element => element.DataElementExtendedGuid.Equals(alias.DataElementExtendedGuid));
        Assert.DoesNotContain(link.Elements, element => element.DataElementExtendedGuid.Equals(addLink.ExpectedStorageIndex));
        Assert.False(ClientKnowledge.FromElements(link.Elements).Contains(aliasSerial));
        Assert.False(ClientKnowledge.FromElements(link.Elements).Contains(expectation.Serial));
        Assert.Throws<OneNoteOnlineCoherencyException>(() => ApplyWire(link, addLink, linkUpload));

        var (addPage, pageUpload) = Upload([fixture.PageMapping, fixture.PageRevisionMapping], [],
            fixture.PageRevision, fixture.PageGroup, fixture.PageHead);
        var page = ApplyWire(link, addPage, pageUpload);
        Assert.Empty(OneNoteOnlineStore.Read(page, OneNoteOnlineReadProfile.OneDrive).PendingCells);
        Assert.Contains(fixture.Page, OneNoteOnlineStore.Read(page).DataCells);
        Assert.Equal("First draft", fixture.GetText(page));

        var newGroup = Group(NewId(),
            new Item(fixture.Text, 1, Properties([], [], (0x1C001C22, Atom("Revised text")))));
        var newRevision = NewId();
        var updatedRevision = Revision(NewId(), newRevision, fixture.PageRevisionMapping.Revision!, newGroup.DataElementExtendedGuid);
        var updatedHead = Cell(NewId(), newRevision);
        var (edit, editUpload) = Upload([CellMapping(fixture.Page, updatedHead), RevisionMapping(newRevision, updatedRevision)],
            [ReadMappings(page).Single(mapping => fixture.Page.Equals(mapping.Cell))],
            updatedRevision, newGroup, updatedHead);
        var edited = ApplyWire(page, edit, editUpload);
        Assert.Equal("Revised text", fixture.GetText(edited));
        Assert.Equal("First draft", fixture.GetText(page));
        Assert.Equal(fixture.SectionBase, before.GetCurrentRevision(fixture.Before.DataCell));
        Assert.Contains(fixture.PageGroup.DataElementExtendedGuid, edited.GetRequiredElements(fixture.Page));
        Assert.Contains(fixture.SectionGroup.DataElementExtendedGuid, edited.GetRequiredElements(fixture.Before.DataCell));
        Assert.All(ReadMappings(page).Where(mapping => !fixture.Page.Equals(mapping.Cell)),
            mapping => Assert.Contains(mapping, ReadMappings(edited)));
        var knowledge = ClientKnowledge.FromElements(edited.Elements);
        Assert.True(knowledge.Contains(initialMapping.Serial));
        Assert.True(knowledge.Contains(newGroup.SerialNumber));
        Assert.All(ReadMappings(edited), mapping => Assert.True(knowledge.Contains(mapping.Serial)));
        Assert.Equal("Revised text", fixture.GetText(
            GenericPartitionGraphSnapshot.Create(edited.Elements, edited.StorageIndex)));
    }

    [Fact]
    public void AddsATocEntryWithOneFourElementPutAndNoExpectedIndex()
    {
        var graph = OneNoteOnlineFactory.CreateTableOfContents("Notebook.onetoc2");
        var toc = OneNoteOnlineStore.Read(graph);
        var sectionId = Guid.NewGuid();
        var entry = NewId();
        var group = Group(NewId(),
            new Item(toc.ContentRoot, 1, Properties([entry], [], (0x24001CF6, U32(1))), [entry]),
            new Item(entry, 4, U32(0x00020001)),
            new Item(entry, 1, Properties([], [], (0x1C001D6B, Atom("Notes.one\0")),
                (0x1C001D94, [.. U32(16), .. sectionId.ToByteArray()]), (0x14001CB9, U32(1)))));
        group.SerialNumber = SerialNumber.Null;
        var currentRevision = graph.GetCurrentRevision(toc.DataCell);
        var revisionId = NewId();
        var revision = Revision(NewId(), revisionId, currentRevision, group.DataElementExtendedGuid);
        revision.SerialNumber = SerialNumber.Null;
        var head = Cell(NewId(), revisionId);
        var (put, supplied) = Upload([CellMapping(toc.DataCell, head), RevisionMapping(revisionId, revision)], [], group, revision, head);
        Assert.Equal(4, supplied.Length);

        var merged = ApplyWire(graph, put, supplied);
        var after = OneNoteOnlineStore.Read(merged, OneNoteOnlineReadProfile.OneDrive);
        Assert.Equal(toc.Header, after.Header);
        Assert.Equal(toc.Kind, after.Kind);
        var entryData = merged.GetObjectPartitions(after.DataCell, entry).Single(partition => partition.Declaration.PartitionId == 1);
        var properties = new Dictionary<uint, ReadOnlyMemory<byte>>();
        int budget = 32;
        OneNotePropertySet.Validate(entryData, after.DataCell, after.DataCell.LongId, ref budget, properties);
        Assert.Equal("Notes.one\0", Encoding.Unicode.GetString(properties[0x1C001D6B].Span));
        Assert.Equal(sectionId, new Guid(properties[0x1C001D94].Span));
        Assert.All(merged.Elements.Where(element => supplied.Any(input => input.DataElementExtendedGuid.Equals(element.DataElementExtendedGuid))),
            element => Assert.False(element.SerialNumber.IsNull));
    }

    [Fact]
    public void ReusesIdenticalElementsAndRejectsPackageAndStoredIdCollisions()
    {
        var fixture = new SectionEdit();
        var graph = fixture.Before.Graph;
        var (put, supplied) = Upload([fixture.SectionMapping, fixture.SectionRevisionMapping], [],
            fixture.SectionRevision, fixture.SectionGroup, fixture.SectionHead);
        var result = ApplyWire(graph, put, [.. supplied, fixture.SectionGroup]);
        Assert.Same(result, OneNoteOnlineChanges.Apply(result, put, supplied));

        var different = new DataElement(fixture.SectionGroup.DataElementType, fixture.SectionGroup.DataElementExtendedGuid,
            fixture.SectionGroup.SerialNumber) { Data = [1] };
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.Apply(graph, put, [.. supplied, different]));
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.Apply(result, put,
            supplied.Select(element => element == fixture.SectionGroup ? different : element)));

        var changedIndex = Index(put.StorageIndex, [fixture.SectionMapping]);
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.Apply(result, put,
            supplied.Select(element => element.DataElementExtendedGuid.Equals(put.StorageIndex) ? changedIndex : element)));
    }

    [Fact]
    public void RejectsStaleAndImpliedNullExpectations()
    {
        var fixture = new SectionEdit();
        var graph = fixture.Before.Graph;
        var stale = Cell(NewId(), NewId());
        var (put, supplied) = Upload([fixture.SectionMapping, fixture.SectionRevisionMapping], [CellMapping(fixture.Before.DataCell, stale)],
            fixture.SectionRevision, fixture.SectionGroup, fixture.SectionHead, stale);
        Assert.Throws<OneNoteOnlineCoherencyException>(() => OneNoteOnlineChanges.Apply(graph, put, supplied));

        (put, supplied) = Upload([fixture.SectionMapping, fixture.SectionRevisionMapping], [],
            fixture.SectionRevision, fixture.SectionGroup, fixture.SectionHead);
        put.Flags |= 1;
        Assert.Throws<OneNoteOnlineCoherencyException>(() => OneNoteOnlineChanges.Apply(graph, put, supplied));
    }

    [Fact]
    public void RejectsUnrootedMappingsWhenRequested()
    {
        var fixture = new SectionEdit();
        var (put, supplied) = Upload([fixture.PageMapping, fixture.PageRevisionMapping], [],
            fixture.PageHead, fixture.PageRevision, fixture.PageGroup);
        Assert.Throws<OneNoteOnlineCoherencyException>(() => OneNoteOnlineChanges.Apply(fixture.Before.Graph, put, supplied));

        put.AdditionalFlagsBits = 0;
        var accepted = OneNoteOnlineChanges.Apply(fixture.Before.Graph, put, supplied);
        Assert.Contains(fixture.Page, accepted.Cells);
        Assert.DoesNotContain(fixture.Page, OneNoteOnlineStore.Read(accepted).DataCells);

        var (expected, withExpected) = Upload([fixture.SectionMapping, fixture.SectionRevisionMapping], [fixture.PageMapping],
            fixture.SectionHead, fixture.SectionRevision, fixture.SectionGroup);
        Assert.Throws<OneNoteOnlineCoherencyException>(() => OneNoteOnlineChanges.Apply(accepted, expected, withExpected));
    }

    [Theory]
    [InlineData(0x02, 0x20)]
    [InlineData(0x04, 0x20)]
    [InlineData(0x80, 0x20)]
    [InlineData(0x38, 0x10)]
    [InlineData(0x38, 0x01)]
    public void RejectsUnsupportedFlags(byte flags, ushort additional)
    {
        var fixture = new SectionEdit();
        var put = new PutChangesSubRequestData { Flags = flags, HasAdditionalFlags = true, AdditionalFlagsBits = additional };
        Assert.Throws<NotSupportedException>(() => OneNoteOnlineChanges.Apply(fixture.Before.Graph, put, []));
    }

    [Fact]
    public void RejectsTruncatedPartialUnknownAndDanglingChanges()
    {
        var fixture = new SectionEdit();
        var graph = fixture.Before.Graph;
        var (put, supplied) = Upload([fixture.SectionMapping, fixture.SectionRevisionMapping], [],
            fixture.SectionRevision, fixture.SectionGroup, fixture.SectionHead);

        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.Apply(graph, put,
            supplied.Where(element => element != fixture.SectionGroup)));
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.Apply(graph, put,
            supplied.Where(element => !element.DataElementExtendedGuid.Equals(put.StorageIndex))));
        put.ExpectedStorageIndex = NewId();
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.Apply(graph, put, supplied));
        put.ExpectedStorageIndex = ExGuid.Null;
        var truncated = new DataElement(fixture.SectionRevision.DataElementType, fixture.SectionRevision.DataElementExtendedGuid,
            SerialNumber.Null) { Data = fixture.SectionRevision.Data![..^1] };
        var error = Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.Apply(graph, put,
            supplied.Select(element => element == fixture.SectionRevision ? truncated : element)));
        Assert.Null(error.InnerException);

        foreach (var type in new[] { DataElementType.FragmentDataElementData, (DataElementType)0xFF })
        {
            var unsupported = new DataElement(type, NewId(), SerialNumber.Null) { Data = [] };
            Assert.Throws<NotSupportedException>(() => OneNoteOnlineChanges.Apply(graph, put, [.. supplied, unsupported]));
        }

        var orphan = Cell(NewId(), fixture.SectionBase);
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.Apply(graph, put, [.. supplied, orphan]));
        put.AdditionalFlagsTrailingBytes = [0x80];
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.Apply(graph, put, supplied));
    }

    [Fact]
    public void RejectsRemovingAReferencedPageAndRepointingAHistoricalRevision()
    {
        var fixture = new SectionEdit();
        var (put, supplied) = Upload([fixture.SectionMapping, fixture.SectionRevisionMapping, fixture.PageMapping, fixture.PageRevisionMapping],
            [], fixture.SectionHead, fixture.SectionRevision, fixture.SectionGroup, fixture.PageHead, fixture.PageRevision, fixture.PageGroup);
        var graph = OneNoteOnlineChanges.Apply(fixture.Before.Graph, put, supplied);
        var (delete, tombstone) = Upload([fixture.PageMapping with { Target = ExGuid.Null, Serial = SerialNumber.Null }], []);
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.Apply(graph, delete, tombstone));

        var replacement = Revision(NewId(), fixture.SectionBase, ExGuid.Null, fixture.SectionGroup.DataElementExtendedGuid,
            (1, fixture.Before.ContentRoot));
        var (redirect, upload) = Upload([RevisionMapping(fixture.SectionBase, replacement)], [], replacement);
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.Apply(graph, redirect, upload));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RejectsReplacingTheFileIdentityOrKind(bool replaceKind)
    {
        var graph = OneNoteOnlineFactory.CreateSection("Notes.one");
        var replacement = replaceKind ? OneNoteOnlineFactory.CreateTableOfContents("Notebook.onetoc2")
            : OneNoteOnlineFactory.CreateSection("Other.one");
        var (put, supplied) = Upload(ReadMappings(replacement), [],
            replacement.Elements.Where(element => !element.DataElementExtendedGuid.Equals(replacement.StorageIndex)).ToArray());
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.Apply(graph, put, supplied));
    }

    [Fact]
    public void ReusesCurrentLimitsAndRejectsCollidingMappingSerials()
    {
        var fixture = new SectionEdit();
        var graph = fixture.Before.Graph;
        var (put, supplied) = Upload([fixture.SectionMapping, fixture.SectionRevisionMapping], [],
            fixture.SectionRevision, fixture.SectionGroup, fixture.SectionHead);
        var limited = GenericPartitionGraphSnapshot.Create(graph.Elements, graph.StorageIndex,
            new GenericGraphLimits(MaxElements: graph.ElementCount));
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.Apply(limited, put, supplied));

        var existing = ReadMappings(graph).Single(mapping => fixture.Before.DataCell.Equals(mapping.Cell));
        var badIndex = Index(put.StorageIndex, [fixture.SectionMapping with { Serial = existing.Serial }, fixture.SectionRevisionMapping]);
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.Apply(graph, put,
            supplied.Select(element => element.DataElementExtendedGuid.Equals(put.StorageIndex) ? badIndex : element)));
    }

    private static GenericPartitionGraphSnapshot ApplyWire(GenericPartitionGraphSnapshot current,
        PutChangesSubRequestData put, DataElement[] supplied)
    {
        var writer = new BinaryWriterEx();
        new DataElementPackage { DataElements = supplied.ToList() }.Serialize(writer, FsshttpbSerializationProfile.SharePoint13_11);
        var package = DataElementPackage.Deserialize(new BinaryReaderEx(writer.ToArray()));
        return OneNoteOnlineChanges.Apply(current, put, package.DataElements);
    }

    private static (PutChangesSubRequestData Put, DataElement[] Elements) Upload(IReadOnlyList<StorageIndexMapping> proposed,
        IReadOnlyList<StorageIndexMapping> expected, params DataElement[] records)
    {
        var proposedIndex = Index(NewId(), proposed);
        var put = new PutChangesSubRequestData
        {
            StorageIndex = proposedIndex.DataElementExtendedGuid,
            Flags = 0x38,
            HasAdditionalFlags = true,
            AdditionalFlagsBits = 0x20,
        };
        if (expected.Count == 0) return (put, [proposedIndex, .. records]);
        var expectedIndex = Index(NewId(), expected);
        put.ExpectedStorageIndex = expectedIndex.DataElementExtendedGuid;
        return (put, [proposedIndex, expectedIndex, .. records]);
    }

    private static IReadOnlyList<StorageIndexMapping> ReadMappings(GenericPartitionGraphSnapshot graph) =>
        StorageIndexPatch.Read(graph.Elements.Single(element => element.DataElementExtendedGuid.Equals(graph.StorageIndex)));

    private static DataElement Index(ExGuid id, IEnumerable<StorageIndexMapping> mappings) =>
        new(DataElementType.StorageIndexDataElementData, id, SerialNumber.Null) { Data = StorageIndexPatch.Serialize(mappings) };

    private static StorageIndexMapping CellMapping(CellId cell, DataElement manifest) =>
        new(StreamObjectTypeHeaderStart.StorageIndexCellMapping, null, cell, manifest.DataElementExtendedGuid, SerialNumber.Null);

    private static StorageIndexMapping RevisionMapping(ExGuid revision, DataElement manifest) =>
        new(StreamObjectTypeHeaderStart.StorageIndexRevisionMapping, revision, null, manifest.DataElementExtendedGuid, SerialNumber.Null);

    private static DataElement Cell(ExGuid id, ExGuid revision) =>
        StorageManifestBuilder.BuildCellManifestDataElement(id, SerialNumber.Null, revision);

    private static DataElement Revision(ExGuid id, ExGuid revision, ExGuid parent, ExGuid group,
        params (uint Role, ExGuid Object)[] roots) =>
        Element(DataElementType.RevisionManifestDataElementData, id, writer =>
        {
            Record(writer, StreamObjectTypeHeaderStart.RevisionManifest, body => { revision.Serialize(body); parent.Serialize(body); });
            foreach (var (role, obj) in roots)
                Record(writer, StreamObjectTypeHeaderStart.RevisionManifestRootDeclare,
                    body => { new ExGuid(role, Roles).Serialize(body); obj.Serialize(body); });
            Record(writer, StreamObjectTypeHeaderStart.RevisionManifestObjectGroupReferences, group.Serialize);
        });

    private static ExGuid NewId() => new(1, Guid.NewGuid());

    private static byte[] U32(uint value) => [(byte)value, (byte)(value >> 8), (byte)(value >> 16), (byte)(value >> 24)];

    private static byte[] Atom(string text)
    {
        var bytes = Encoding.Unicode.GetBytes(text);
        return [.. U32((uint)bytes.Length), .. bytes];
    }

    private static byte[] Properties(ExGuid[] objects, CellId[] cells, params (uint Id, byte[] Value)[] props)
    {
        var writer = new BinaryWriterEx();
        writer.WriteUInt32((uint)objects.Length | (cells.Length == 0 ? 0x80000000u : 0));
        for (int i = 0; i < objects.Length; i++)
            writer.WriteUInt32(((uint)(i + 1) << 8) | objects[i].Value);
        if (cells.Length > 0)
        {
            writer.WriteUInt32((uint)cells.Length);
            for (int i = 0; i < cells.Length; i++)
                writer.WriteUInt32(((uint)(i + 1) << 8) | cells[i].ShortId.Value);
        }
        writer.WriteUInt16((ushort)props.Length);
        foreach (var prop in props) writer.WriteUInt32(prop.Id);
        foreach (var prop in props) writer.WriteBytes(prop.Value);
        return writer.ToArray();
    }

    private sealed class SectionEdit
    {
        public readonly OneNoteOnlineStore Before = OneNoteOnlineStore.Read(OneNoteOnlineFactory.CreateSection("Notes.one"));
        public readonly ExGuid SectionBase, Text = NewId();
        public readonly CellId Page;
        public readonly DataElement SectionGroup, SectionRevision, SectionHead, PageGroup, PageRevision, PageHead;
        public readonly StorageIndexMapping SectionMapping, SectionRevisionMapping, PageMapping, PageRevisionMapping;

        public SectionEdit()
        {
            SectionBase = Before.Graph.GetCurrentRevision(Before.DataCell);
            var sectionRevision = NewId();
            var pageRevision = NewId();
            Page = new(Before.DataCell.LongId, NewId());
            var series = NewId();
            var metadata = NewId();
            var pageManifest = NewId();
            var pageNode = NewId();
            var outline = NewId();
            var outlineElement = NewId();
            SectionGroup = Group(NewId(),
                new Item(Before.ContentRoot, 1, Properties([series], [], (0x24001C20, U32(1))), [series]),
                new Item(series, 4, U32(0x00060008)),
                new Item(series, 1, Properties([], [Page], (0x2C001D63, U32(1))), Cells: [Page]));
            SectionRevision = Revision(NewId(), sectionRevision, SectionBase, SectionGroup.DataElementExtendedGuid);
            SectionHead = Cell(NewId(), sectionRevision);
            SectionMapping = CellMapping(Before.DataCell, SectionHead);
            SectionRevisionMapping = RevisionMapping(sectionRevision, SectionRevision);

            PageGroup = Group(NewId(),
                new Item(pageManifest, 4, U32(0x00060037)),
                new Item(pageManifest, 1, Properties([pageNode], [], (0x24001C1F, U32(1))), [pageNode]),
                new Item(metadata, 4, U32(0x00020030)),
                new Item(metadata, 1, Properties([], [], (0x1C001CF3, Atom("Page")))),
                new Item(pageNode, 4, U32(0x0006000B)),
                new Item(pageNode, 1, Properties([outline], [], (0x24001C20, U32(1))), [outline]),
                new Item(outline, 4, U32(0x0006000C)),
                new Item(outline, 1, Properties([outlineElement], [], (0x24001C20, U32(1))), [outlineElement]),
                new Item(outlineElement, 4, U32(0x0006000D)),
                new Item(outlineElement, 1, Properties([Text], [], (0x24001C1F, U32(1))), [Text]),
                new Item(Text, 4, U32(0x0006000E)),
                new Item(Text, 1, Properties([], [], (0x1C001C22, Atom("First draft")))));
            PageRevision = Revision(NewId(), pageRevision, ExGuid.Null, PageGroup.DataElementExtendedGuid,
                (1, pageManifest), (2, metadata));
            PageHead = Cell(NewId(), pageRevision);
            PageMapping = CellMapping(Page, PageHead);
            PageRevisionMapping = RevisionMapping(pageRevision, PageRevision);
        }

        public string GetText(GenericPartitionGraphSnapshot graph)
        {
            var obj = graph.GetObjectPartitions(Page, Text).Single(partition => partition.Declaration.PartitionId == 1);
            var properties = new Dictionary<uint, ReadOnlyMemory<byte>>();
            int budget = 32;
            OneNotePropertySet.Validate(obj, Page, Page.LongId, ref budget, properties);
            return Encoding.Unicode.GetString(properties[0x1C001C22].Span);
        }
    }
}
