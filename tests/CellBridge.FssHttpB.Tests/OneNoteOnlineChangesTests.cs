using System.Text;
using CellBridge.FssHttpB;
using static CellBridge.Tests.GraphFixture;
using static CellBridge.Tests.OneNoteEditFixture;

namespace CellBridge.FssHttpB.Tests;

public sealed class OneNoteOnlineChangesTests
{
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
        Assert.Equal("First draft", GetText(fixture, page));

        var newGroup = Group(NewId(),
            new Item(fixture.Text, 1, Properties([], [], (0x1C001C22, Atom("Revised text")))));
        var newRevision = NewId();
        var updatedRevision = Revision(NewId(), newRevision, fixture.PageRevisionMapping.Revision!, newGroup.DataElementExtendedGuid);
        var updatedHead = Cell(NewId(), newRevision);
        var (edit, editUpload) = Upload([CellMapping(fixture.Page, updatedHead), RevisionMapping(newRevision, updatedRevision)],
            [ReadMappings(page).Single(mapping => fixture.Page.Equals(mapping.Cell))],
            updatedRevision, newGroup, updatedHead);
        var edited = ApplyWire(page, edit, editUpload);
        Assert.Equal("Revised text", GetText(fixture, edited));
        Assert.Equal("First draft", GetText(fixture, page));
        Assert.Equal(fixture.SectionBase, before.GetCurrentRevision(fixture.Before.DataCell));
        Assert.Contains(fixture.PageGroup.DataElementExtendedGuid, edited.GetRequiredElements(fixture.Page));
        Assert.Contains(fixture.SectionGroup.DataElementExtendedGuid, edited.GetRequiredElements(fixture.Before.DataCell));
        Assert.All(ReadMappings(page).Where(mapping => !fixture.Page.Equals(mapping.Cell)),
            mapping => Assert.Contains(mapping, ReadMappings(edited)));
        var knowledge = ClientKnowledge.FromElements(edited.Elements);
        Assert.True(knowledge.Contains(initialMapping.Serial));
        Assert.True(knowledge.Contains(newGroup.SerialNumber));
        Assert.All(ReadMappings(edited), mapping => Assert.True(knowledge.Contains(mapping.Serial)));
        Assert.Equal("Revised text", GetText(fixture,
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

    private static string GetText(SectionEdit fixture, GenericPartitionGraphSnapshot graph)
    {
        var obj = graph.GetObjectPartitions(fixture.Page, fixture.Text).Single(partition => partition.Declaration.PartitionId == 1);
        var properties = new Dictionary<uint, ReadOnlyMemory<byte>>();
        int budget = 32;
        OneNotePropertySet.Validate(obj, fixture.Page, fixture.Page.LongId, ref budget, properties);
        return Encoding.Unicode.GetString(properties[0x1C001C22].Span);
    }
}
