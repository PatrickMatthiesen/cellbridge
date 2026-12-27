using CellBridge.FssHttpB;
using static CellBridge.Tests.GraphFixture;
using static CellBridge.Tests.OneNoteEditFixture;

namespace CellBridge.FssHttpB.Tests;

public sealed class OneNoteOnlineCreateSectionTests
{
    [Fact]
    public void NormalizesExplicitInitialPutAndKeepsItsProposedIndexImmutable()
    {
        var source = OneNoteOnlineFactory.CreateSection("Notes.one");
        var (put, supplied) = InitialUpload(source);
        var originalIndex = supplied[0];
        var expectedIndex = supplied[1];
        expectedIndex.SerialNumber = new(Guid.NewGuid(), 1);
        var expectations = StorageIndexPatch.Read(expectedIndex).ToArray();
        expectations[0] = expectations[0] with { Serial = new(Guid.NewGuid(), 1) };
        expectedIndex.Data = StorageIndexPatch.Serialize(expectations);

        var request = new FsshttpbCellRequest
        {
            ProtocolVersion = 14,
            SubRequests = { new(RequestTypes.PutChanges) { RequestId = 1, Data = put } },
            DataElementPackage = new() { DataElements = supplied.ToList() },
        };
        var writer = new BinaryWriterEx();
        request.Serialize(writer);
        var parsed = FsshttpbCellRequest.Deserialize(new(writer.ToArray()));
        var wirePut = Assert.IsType<PutChangesSubRequestData>(Assert.Single(parsed.SubRequests).Data);
        var graph = OneNoteOnlineChanges.CreateSection(wirePut, parsed.DataElementPackage!.DataElements, new());

        var store = OneNoteOnlineStore.Read(graph, OneNoteOnlineReadProfile.OneDrive);
        Assert.Equal(OneNoteOnlineKind.Section, store.Kind);
        Assert.Equal(OneNoteOnlineStore.Read(source).Header, store.Header);
        Assert.Empty(store.PendingCells);
        Assert.Equal(9, graph.ElementCount);
        Assert.NotEqual(put.StorageIndex, graph.StorageIndex);
        Assert.DoesNotContain(graph.Elements, element => element.DataElementExtendedGuid.Equals(put.ExpectedStorageIndex));
        Assert.Equal(originalIndex.Data, graph.Elements.Single(element =>
            element.DataElementExtendedGuid.Equals(put.StorageIndex)).Data);
        Assert.All(graph.Elements, element => Assert.False(element.SerialNumber.IsNull));

        var proposed = StorageIndexPatch.Read(originalIndex);
        var normalized = ReadMappings(graph);
        Assert.Equal(proposed, normalized.Select((mapping, index) => mapping with { Serial = proposed[index].Serial }));
        Assert.Equal(proposed[0].Serial, normalized[0].Serial);
        Assert.All(normalized.Skip(1), mapping => Assert.Equal(graph.StorageIndex.Guid, mapping.Serial.Guid));
        var knowledge = ClientKnowledge.FromElements(graph.Elements);
        Assert.All(normalized, mapping => Assert.True(knowledge.Contains(mapping.Serial)));
        Assert.False(knowledge.Contains(expectedIndex.SerialNumber));
        Assert.False(knowledge.Contains(expectations[0].Serial));
        Assert.Throws<OneNoteOnlineCoherencyException>(() => OneNoteOnlineChanges.Apply(graph, put, supplied));
    }

    [Fact]
    public void RejectsImplicitIncompleteForeignAndNonNullExpectations()
    {
        var (put, supplied) = InitialUpload(OneNoteOnlineFactory.CreateSection("Notes.one"));
        var expectedIndex = supplied[1];
        var expected = StorageIndexPatch.Read(expectedIndex);
        var expectedId = put.ExpectedStorageIndex;

        put.ExpectedStorageIndex = ExGuid.Null;
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.CreateSection(put, supplied, new()));
        put.ExpectedStorageIndex = put.StorageIndex;
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.CreateSection(put, supplied, new()));
        put.ExpectedStorageIndex = expectedId;
        put.Flags |= 1;
        Assert.Throws<NotSupportedException>(() => OneNoteOnlineChanges.CreateSection(put, supplied, new()));
        put.Flags ^= 1;

        var revision = StorageIndexPatch.Read(supplied[0]).First(mapping => mapping.Revision is not null);
        StorageIndexMapping[][] invalid =
        [
            [.. expected.Skip(1)],
            [.. expected, revision with { Target = ExGuid.Null }],
            [expected[0], expected[1], expected[2] with { Cell = new(NewId(), NewId()) }],
            [expected[0], expected[1] with { Target = NewId() }, expected[2]],
            [expected[0], expected[1], expected[1]],
        ];
        foreach (var mappings in invalid)
        {
            expectedIndex.Data = StorageIndexPatch.Serialize(mappings);
            Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.CreateSection(put, supplied, new()));
        }
    }

    [Fact]
    public void RejectsDuplicateElementsAliasedRevisionIdsAndReusedSerials()
    {
        var (put, supplied) = InitialUpload(OneNoteOnlineFactory.CreateSection("Notes.one"));
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.CreateSection(put, supplied, new(MaxElements: 8)));
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.CreateSection(put, supplied, new(MaxPayloadBytes: 10)));
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.CreateSection(put, supplied, new(MaxReferenceVisits: 4)));
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.CreateSection(put, [.. supplied[..^1], supplied[^2]], new()));

        var mappings = StorageIndexPatch.Read(supplied[0]);
        var revision = mappings.First(mapping => mapping.Revision is not null);
        var manifest = supplied.Single(element => element.DataElementExtendedGuid.Equals(revision.Target));
        var aliased = new DataElement(manifest.DataElementType, revision.Revision!, manifest.SerialNumber) { Data = manifest.Data };
        supplied[0].Data = StorageIndexPatch.Serialize(mappings.Select(mapping => mapping == revision
            ? revision with { Target = aliased.DataElementExtendedGuid } : mapping));
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.CreateSection(put,
            supplied.Select(element => element == manifest ? aliased : element), new()));

        supplied[0].Data = StorageIndexPatch.Serialize(mappings);
        manifest.SerialNumber = mappings[0].Serial;
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.CreateSection(put, supplied, new()));
    }

    [Fact]
    public void RejectsIncompleteOrUnrelatedSectionDataAndToc()
    {
        var source = OneNoteOnlineFactory.CreateSection("Notes.one");
        var (put, supplied) = InitialUpload(source);
        var store = OneNoteOnlineStore.Read(source);
        var revision = source.ReadRevisionMetadata(source.GetCurrentRevision(store.DataCell));
        var groupId = Assert.Single(revision.ObjectGroups);
        var group = supplied.Single(element => element.DataElementExtendedGuid.Equals(groupId));
        var incomplete = Group(NewId(), new Item(NewId(), 1, []));
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.CreateSection(put,
            supplied.Select(element => element == group ? incomplete : element), new()));

        var pendingCell = new CellId(store.DataCell.LongId, NewId());
        var objects = source.ReadObjectGroup(groupId).Select(obj =>
            obj.ObjectGuid.Equals(store.ContentRoot) && obj.Declaration.PartitionId == 1
                ? new Item(obj.ObjectGuid, 1, Properties([], [pendingCell], (0x2C001D63, U32(1))), Cells: [pendingCell])
                : new Item(obj.ObjectGuid, obj.Declaration.PartitionId, obj.Content));
        group.Data = Group(groupId, objects.ToArray()).Data;
        var error = Assert.Throws<InvalidDataException>(() => OneNoteOnlineChanges.CreateSection(put, supplied, new()));
        Assert.Contains("incomplete child cells", error.Message);

        var (toc, tocElements) = InitialUpload(OneNoteOnlineFactory.CreateTableOfContents("Notebook.onetoc2"));
        Assert.Throws<NotSupportedException>(() => OneNoteOnlineChanges.CreateSection(toc, tocElements, new()));
    }

    private static (PutChangesSubRequestData, DataElement[]) InitialUpload(GenericPartitionGraphSnapshot graph)
    {
        var proposed = ReadMappings(graph).Select((mapping, index) =>
            index == 0 ? mapping : mapping with { Serial = SerialNumber.Null }).ToArray();
        var expected = proposed.Where(mapping => mapping.Revision is null)
            .Select(mapping => mapping with { Target = ExGuid.Null, Serial = SerialNumber.Null }).ToArray();
        var records = graph.Elements.Where(element => !element.DataElementExtendedGuid.Equals(graph.StorageIndex)).ToArray();
        foreach (var record in records.Skip(1)) record.SerialNumber = SerialNumber.Null;
        return Upload(proposed, expected, records);
    }
}
