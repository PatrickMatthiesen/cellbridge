using CellBridge.FssHttpB;
using System.Text;
using static CellBridge.Tests.GraphFixture;

public sealed class OneNoteOnlineStoreTests
{
    private static readonly ExGuid Content = Id(80), Metadata = Id(81), Child = Id(82), File = Id(83), Blob = Id(84);
    private static readonly Guid Roles = new("4A3717F8-1C14-49E7-9526-81D942DE1741");
    private static readonly ExGuid Context = new(1, new("84DEFAB9-AAA3-4A0D-A3A8-520C77AC7073"));
    private static readonly CellId SectionCell = new(Context, Id(85)), PageCell = new(Context, Id(86));
    private static readonly CellId NullCell = new(ExGuid.Null, ExGuid.Null);
    private static readonly ExGuid HeaderObject = new(1, new("B4760B1A-FBDF-4AE3-9D08-53219D8A8D21"));
    private static readonly ExGuid HeaderRevision = new(0xAB, new("AABB0000-0000-0000-0000-000000000000"));
    private static readonly ExGuid HeaderGroup = new(0x800000AB, new("8CFB2DF1-68C7-43C0-A37C-04B9100893CE"));
    // MS-ONESTORE 3.1 file header values, wrapped as 2.7.2 properties.
    private static readonly Guid FileIdentity = new("8DFAB807-A83A-4AC0-9393-E1DD0691CFB8");
    private static readonly Guid FileAncestor = new("E2FA6D4F-08F1-4E6B-B156-0EDFB16FB083");
    private static readonly byte[] EmbeddedBytes = [0x50, 0x4B, 0x03, 0x04, 0xFF, 0xFF];

    [Fact]
    public async Task SectionAndPagePreserveBaseRevisionOpaquePropertiesAndDeclaredBlob()
    {
        var fixture = new Fixture();
        var graph = fixture.Graph();
        var store = OneNoteOnlineStore.Read(graph);

        Assert.Equal(OneNoteOnlineKind.Section, store.Kind);
        Assert.Equal(new(FileIdentity, FileAncestor, 0x2A, 0xCEBE8422), store.Header);
        Assert.Equal(SectionCell, store.DataCell);
        Assert.Equal(Content, store.ContentRoot);
        Assert.Equal(2, store.DataCells.Count);
        Assert.Contains(PageCell, store.DataCells);
        Assert.Contains(Blob, graph.GetRequiredElements(SectionCell));
        Assert.DoesNotContain(Id(99), graph.GetRequiredElements(SectionCell));
        Assert.Equal(new[] { Child, ExGuid.Null, Child }, graph.GetObjectPartitions(SectionCell, Content)
            .Single(obj => obj.Declaration.PartitionId == 1).ObjectReferences);
        Assert.Equal(new[] { PageCell, NullCell }, graph.GetObjectPartitions(SectionCell, Child)
            .Single(obj => obj.Declaration.PartitionId == 1).CellReferences);
        var blob = graph.GetObjectPartitions(PageCell, File).Single(obj => obj.Declaration.PartitionId == 2);
        Assert.Equal(Blob, blob.Declaration.BlobReference);
        Assert.Equal(EmbeddedBytes, blob.Content);
        blob.Content[0] = 0;
        store.ContentRoot.Value = 0;
        store.DataCell.LongId.Value = 0;
        Assert.Equal(Content, store.ContentRoot);
        Assert.Equal(SectionCell, store.DataCell);

        // Preserve the original element bytes, including historical records and an opaque unused BLOB.
        int visited = 0;
        await store.Graph.VisitElementsAsync(async (element, payload) =>
        {
            using var bytes = new MemoryStream();
            await payload.CopyToAsync(bytes);
            var original = fixture.Elements.Single(e => e.DataElementExtendedGuid.Equals(element.DataElementExtendedGuid));
            Assert.Equal(original.DataElementType, element.DataElementType);
            Assert.Equal(original.SerialNumber, element.SerialNumber);
            Assert.Equal(original.Data, bytes.ToArray());
            visited++;
        });
        Assert.Equal(fixture.Elements.Count, visited);
        var wire = new BinaryWriterEx();
        new DataElementPackage { DataElements = store.Graph.Elements.ToList() }.Serialize(wire);
        var preserved = DataElementPackage.Deserialize(new(wire.ToArray()));
        Assert.Equal(fixture.Elements.Count, preserved.DataElements.Count);
        foreach (var (original, copy) in fixture.Elements.Zip(preserved.DataElements))
            Assert.Equal(original.Data, copy.Data);
        Assert.Equal(OneNoteOnlineKind.Section,
            OneNoteOnlineStore.Read(GenericPartitionGraphSnapshot.Create(preserved.DataElements, fixture.Index)).Kind);
        Assert.Throws<InvalidDataException>(() => PartitionGraphSnapshot.Create(fixture.Elements, fixture.Index));
    }

    [Fact]
    public void ReadsTocWithTheSeparateSchemaAndRootClass()
    {
        var fixture = new Fixture(toc: true);
        var store = OneNoteOnlineStore.Read(fixture.Graph());
        Assert.Equal(OneNoteOnlineKind.TableOfContents, store.Kind);
        Assert.Equal(0x1Bu, store.Header.LastWriterVersion);
        Assert.Equal(Guid.Empty, store.Header.AncestorFileId);
        Assert.Equal(SectionCell, Assert.Single(store.DataCells));
        Assert.Equal(Child, Assert.Single(store.Graph.GetObjectPartitions(store.DataCell, store.ContentRoot)
            .Single(obj => obj.Declaration.PartitionId == 1).ObjectReferences));
        Assert.Throws<NotSupportedException>(() => OneNoteOnlineStore.Read(new CellBridge.Tests.GraphFixture([1]).Generic()));
    }

    [Fact]
    public void OnlineSectionCanWaitForAChildCellButNeverForItsOwnRoot()
    {
        var fixture = new Fixture();
        var index = fixture.Elements.Single(e => e.DataElementExtendedGuid.Equals(fixture.Index));
        var mappings = StorageIndexPatch.Read(index);
        index.Data = StorageIndexPatch.Serialize(mappings.Where(m => !PageCell.Equals(m.Cell)));
        Assert.Throws<InvalidDataException>(() => fixture.Graph());
        var pending = GenericPartitionGraphSnapshot.CreateOnline(fixture.Elements, fixture.Index);
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineStore.Read(pending));
        var store = OneNoteOnlineStore.Read(pending, OneNoteOnlineReadProfile.OneDrive);
        Assert.Equal(PageCell, Assert.Single(store.PendingCells));
        Assert.Equal(SectionCell, Assert.Single(store.DataCells));
        Assert.DoesNotContain(Blob, pending.GetRequiredElements(SectionCell));
        index.Data = StorageIndexPatch.Serialize(mappings.Where(m => !SectionCell.Equals(m.Cell)));
        Assert.Throws<InvalidDataException>(() =>
            GenericPartitionGraphSnapshot.CreateOnline(fixture.Elements, fixture.Index));
    }

    [Fact]
    public void ReadsSameSpaceContextsEvenWhenTheyLinkBackToTheDefaultContext()
    {
        var fixture = new Fixture(fault: "contexts");
        var store = OneNoteOnlineStore.Read(fixture.Graph());
        var alternate = Assert.Single(store.DataCells, cell => !cell.LongId.Equals(Context));
        Assert.Equal(SectionCell.ShortId, alternate.ShortId);
        Assert.Contains(PageCell, store.DataCells);
        Assert.Contains(SectionCell, store.Graph.GetObjects(alternate).SelectMany(obj => obj.CellReferences));
    }

    [Fact]
    public void OnlinePageCanPublishTheLinkedHistoryContextInTheNextPut()
    {
        var fixture = new Fixture(fault: "contexts");
        var index = fixture.Elements.Single(e => e.DataElementExtendedGuid.Equals(fixture.Index));
        var mappings = StorageIndexPatch.Read(index);
        var alternate = mappings.Single(m => m.Cell?.ShortId.Equals(SectionCell.ShortId) == true &&
            !m.Cell.LongId.Equals(Context)).Cell!;
        index.Data = StorageIndexPatch.Serialize(mappings.Where(m => !alternate.Equals(m.Cell)));
        Assert.Throws<InvalidDataException>(() => fixture.Graph());
        var graph = GenericPartitionGraphSnapshot.CreateOnline(fixture.Elements, fixture.Index);
        var store = OneNoteOnlineStore.Read(graph, OneNoteOnlineReadProfile.OneDrive);
        Assert.Equal(alternate, Assert.Single(store.PendingCells));
        Assert.Contains(PageCell, store.DataCells);
    }

    [Fact]
    public void OnlyTheDesktopProfileAcceptsAnImplicitFalseFileInvalidFlagWithAGuid()
    {
        var graph = new Fixture(fault: "desktop-image").Graph();
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineStore.Read(graph));
        var store = OneNoteOnlineStore.Read(graph, OneNoteOnlineReadProfile.OneDrive);
        Assert.Equal(EmbeddedBytes, store.Graph.GetObjectPartitions(PageCell, File)
            .Single(p => p.Declaration.PartitionId == 2).Content);
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineStore.Read(
            new Fixture(fault: "no-identity").Graph(), OneNoteOnlineReadProfile.OneDrive));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ReadsIndependentlyAssignedHeaderGroupThroughTheSelectedRevision(bool toc)
    {
        var graph = new Fixture(toc, "header-group").Graph();
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineStore.Read(graph));
        var header = OneNoteOnlineStore.Read(graph, OneNoteOnlineReadProfile.OneDrive).Header;
        Assert.Equal(FileIdentity, header.FileId);
        Assert.Equal(toc ? 0x27u : 0x2Au, header.LastWriterVersion);
    }

    [Fact]
    public void OnlyTheOneDriveProfileAcceptsSectionWriterVersion27()
    {
        var graph = new Fixture(fault: "native-section-version").Graph();
        Assert.Throws<NotSupportedException>(() => OneNoteOnlineStore.Read(graph));
        Assert.Equal(0x27u, OneNoteOnlineStore.Read(graph, OneNoteOnlineReadProfile.OneDrive).Header.LastWriterVersion);
        Assert.Throws<NotSupportedException>(() => OneNoteOnlineStore.Read(
            new Fixture(fault: "header-version").Graph(), OneNoteOnlineReadProfile.OneDrive));
    }

    [Fact]
    public void HeaderOnlyQueryAllowsTheObservedOneDriveSectionMetadataWithoutPublishingAnIncompleteGraph()
    {
        var fixture = new Fixture(fault: "header-only");
        Assert.Throws<InvalidDataException>(() => fixture.Graph());
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineStore.ReadHeaderCell(fixture.Elements, fixture.Index));
        var header = OneNoteOnlineStore.ReadHeaderCell(fixture.Elements, fixture.Index, OneNoteOnlineReadProfile.OneDrive);
        Assert.Equal(FileIdentity, header.FileId);
        Assert.Equal(FileAncestor, header.AncestorFileId);
        Assert.Null(header.LastWriterVersion);
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineStore.ReadHeaderCell(fixture.Elements, fixture.Index,
            OneNoteOnlineReadProfile.OneDrive, new(MaxElements: 2)));
        var full = new Fixture();
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineStore.ReadHeaderCell(full.Elements, full.Index));
    }

    [Theory]
    [InlineData("storage-root")]
    [InlineData("context")]
    [InlineData("header-root")]
    [InlineData("header-property")]
    [InlineData("section-class")]
    [InlineData("section-metadata")]
    [InlineData("references")]
    [InlineData("null-slot")]
    [InlineData("blob")]
    [InlineData("blob-property")]
    [InlineData("partition-order")]
    [InlineData("truncated")]
    [InlineData("duplicate-property")]
    [InlineData("object-cycle")]
    [InlineData("space-cycle")]
    public void RejectsMalformedGraph(string fault)
    {
        var fixture = new Fixture(fault: fault);
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineStore.Read(fixture.Graph()));
    }

    [Theory]
    [InlineData("encryption")]
    [InlineData("header-version")]
    [InlineData("property-type")]
    [InlineData("partition")]
    public void RejectsUnsupportedContent(string fault) =>
        Assert.Throws<NotSupportedException>(() => OneNoteOnlineStore.Read(new Fixture(fault: fault).Graph()));

    [Fact]
    public void BoundsNestedPropertySetsAndRevisionTraversal()
    {
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineStore.Read(new Fixture(fault: "depth").Graph()));
        Assert.Throws<InvalidDataException>(() => new Fixture().Graph(new(MaxRevisionDepth: 1)));
        // The generic graph fits a small object budget, while a property set needs more visits.
        Assert.Throws<InvalidDataException>(() =>
            OneNoteOnlineStore.Read(new Fixture(fault: "property-budget").Graph(new(MaxObjectVisits: 64))));
    }

    private sealed class Fixture
    {
        public ExGuid Index { get; } = Id(1);
        public List<DataElement> Elements { get; } = [];

        public Fixture(bool toc = false, string? fault = null)
        {
            var manifest = Id(2);
            var headerCell = new CellId(Context, new(1, new("111E4CF3-7FEF-4087-AF6A-B9544ACD334D")));
            var dataCell = fault == "context" ? new(SectionCell.ShortId, SectionCell.LongId) : SectionCell;
            var headerGroup = fault is "header-group" or "header-only" ? Id(3) : HeaderGroup;
            var dataRevision = Id(10);
            var baseRevision = Id(11);
            var pageRevision = Id(12);
            var alternate = new CellId(Id(88), SectionCell.ShortId);
            List<(CellId Cell, ExGuid Manifest, ExGuid Revision)> cells =
                [(headerCell, Id(4), HeaderRevision), (dataCell, Id(5), dataRevision), (PageCell, Id(6), pageRevision)];
            List<(ExGuid Revision, ExGuid Element)> revisions =
                [(HeaderRevision, Id(14)), (dataRevision, Id(15)), (baseRevision, Id(16)), (pageRevision, Id(17))];
            if (fault == "header-only")
            {
                cells = [cells[0]];
                revisions = [revisions[0]];
            }
            if (fault == "contexts")
            {
                cells.Add((alternate, Id(7), Id(13)));
                revisions.Add((Id(13), Id(18)));
                Elements.Add(Revision(Id(18), Id(13), ExGuid.Null, Id(23), [(1, Content)]));
                Elements.Add(Group(Id(23), Jcid(Content, 0x00060007),
                    new Item(Content, 1, Props([], [], [0x104], (0x30000001, [])), Cells: [SectionCell])));
            }
            Elements.Add(Element(DataElementType.StorageIndexDataElementData, Index, w =>
            {
                Record(w, StreamObjectTypeHeaderStart.StorageIndexManifestMapping, b => Map(b, manifest));
                foreach (var (cell, target, _) in cells)
                    Record(w, StreamObjectTypeHeaderStart.StorageIndexCellMapping, b => { cell.Serialize(b); Map(b, target); });
                foreach (var (revision, target) in revisions)
                    Record(w, StreamObjectTypeHeaderStart.StorageIndexRevisionMapping, b => { revision.Serialize(b); Map(b, target); });
            }));
            Elements.Add(Element(DataElementType.StorageManifestDataElementData, manifest, w =>
            {
                Guid schema = toc ? new("E4DBFD38-E5C7-408B-A8A1-0E7B421E1F5F") : new("1F937CB4-B26F-445F-B9F8-17E20160E461");
                Record(w, StreamObjectTypeHeaderStart.StorageManifestSchemaGUID, b => b.WriteGuid(schema));
                Root(w, fault == "storage-root" ? Id(98) : new(2, Context.Guid), dataCell);
                Root(w, new(1, new("1A5A319C-C26B-41AA-B9C5-9BD8C44E07D4")), headerCell);
            }));
            foreach (var (_, target, revision) in cells)
                Elements.Add(Element(DataElementType.CellManifestDataElementData, target,
                    w => Record(w, StreamObjectTypeHeaderStart.CellManifestCurrentRevision, revision.Serialize)));

            var dataRoots = new List<(uint Role, ExGuid Object)> { (1, Content) };
            if (!toc && fault != "section-metadata") dataRoots.Add((2, Metadata));
            Elements.Add(Revision(Id(14), HeaderRevision, ExGuid.Null, headerGroup, [(fault == "header-root" ? 2u : 1u, HeaderObject)]));
            if (fault == "header-only")
            {
                Elements.Add(Group(headerGroup, Jcid(HeaderObject, 0), new Item(HeaderObject, 1, Props([], [], [],
                    (0x1C001D94, Sized(FileIdentity.ToByteArray())),
                    (0x1C001D95, Sized(FileAncestor.ToByteArray())),
                    (0x14001D93, U32(0xCEBE8422))))));
                return;
            }
            Elements.Add(Revision(Id(15), dataRevision, baseRevision, Id(20), [(1, Content)]));
            Elements.Add(Revision(Id(16), baseRevision, ExGuid.Null, Id(21),
                fault == "encryption" ? [(3, Child)] : dataRoots));
            Elements.Add(Revision(Id(17), pageRevision, ExGuid.Null, Id(22), [(1, Content), (2, Metadata)]));

            uint version = fault switch
            {
                "header-version" => 1,
                "native-section-version" => 0x27,
                "header-group" when toc => 0x27,
                _ => toc ? 0x1Bu : 0x2Au,
            };
            Elements.Add(Group(headerGroup, new Item(HeaderObject, 1, Props([], [], [],
                (fault == "header-property" ? 0x1C001D90u : 0x1C001D94u, Sized(FileIdentity.ToByteArray())),
                (0x1C001D95, Sized((toc ? Guid.Empty : FileAncestor).ToByteArray())),
                (0x14001D99, U32(version)),
                (0x14001D93, U32(0xCEBE8422))))));
            var contentRefs = toc ? new[] { Child } : new[] { Child, fault == "null-slot" ? Child : ExGuid.Null, Child };
            var content = toc ? Props([0x101], [], [], (0x24000001, U32(1))) :
                Props([0x101, 0, 0x101], [], [], (0x24001C20, U32(fault == "references" ? 2u : 3u)));
            if (fault == "property-type") content = Props([], [], [], (0x3C000001, []));
            if (fault == "truncated") content = Props([], [], [], (0x1C000001, U32(7)));
            if (fault == "duplicate-property") content = Props([], [], [], (0x08000001, []), (0x88000001, []));
            if (fault == "object-cycle")
            {
                content = Props([0x101], [], [], (0x20000001, []));
                contentRefs = [Content];
            }
            if (fault == "property-budget") content = Props([], [], [],
                Enumerable.Range(1, 64).Select(id => (0x04000000u + (uint)id, Array.Empty<byte>())).ToArray());
            if (fault == "depth")
            {
                byte[] nested = [0, 0];
                for (int i = 0; i < 64; i++) nested = [1, 0, .. U32(0x44000001), .. nested];
                content = Props([], [], [], (0x44000001, nested));
            }
            if (fault is "property-type" or "truncated" or "duplicate-property" or "property-budget" or "depth") contentRefs = [];
            var head = new Item(Content, 1, content, contentRefs);
            uint rootClass = toc || fault == "section-class" ? 0x00020001u : 0x00060007u;
            Elements.Add(fault == "partition-order"
                ? Group(Id(20), head, Jcid(Content, rootClass))
                : Group(Id(20), Jcid(Content, rootClass), head));
            byte[] childProperties = [.. U32(1), .. U32(0x44000000), 1, 0, .. U32(0x20000001)];
            var child = fault == "contexts"
                ? new Item(Child, 1, Props([], [0x102, 0], [0x103], (0x2C001D63, U32(2)), (0x30000001, [])),
                    Cells: [alternate, PageCell, NullCell])
                : new Item(Child, 1, Props([0x104], [0x102, 0], [], (0x2C001D63, U32(2)), (0x40000001, childProperties)),
                    [Metadata], Cells: [PageCell, NullCell]);
            Elements.Add(Group(Id(21),
                Jcid(Metadata, 0x00020031), new Item(Metadata, 1, Props([], [], [])),
                Jcid(Child, toc ? 0x00020001u : 0x00060008u),
                toc ? new(Child, 1, Props([], [], [], (0x1C001D94, Sized(FileIdentity.ToByteArray())))) : child));
            var page = fault == "space-cycle"
                ? new Item(Content, 1, Props([0x201], [0x202], [], (0x20000001, []), (0x28000002, [])), [File], Cells: [SectionCell])
                : new Item(Content, 1, Props([0x201], [], [], (0x20000001, [])), [File]);
            var fileProperties = fault switch
            {
                "desktop-image" => Props([], [], [], (0x1C003424, Sized(Encoding.Unicode.GetBytes(".png\0"))),
                    (0x1C00343E, Sized(FileIdentity.ToByteArray()))),
                "no-identity" => Props([], [], [], (0x1C003424, Sized(Encoding.Unicode.GetBytes(".png\0")))),
                _ => Props([], [], [], (0x1C00343E, Sized(FileIdentity.ToByteArray())), (0x0800343D, []),
                    (0x1C003424, Sized(fault == "blob-property" ? [0xFF] : Encoding.Unicode.GetBytes(".bin")))),
            };
            Elements.Add(Group(Id(22),
                Jcid(Content, 0x00060037), page,
                Jcid(Metadata, 0x00020030), new Item(Metadata, 1, Props([], [], [])),
                Jcid(File, fault == "desktop-image" ? 0x00080039u : 0x00080036u), new Item(File, 1, fileProperties),
                new Item(File, fault == "partition" ? 5u : 2u, [], Blob: Blob)));
            if (fault != "blob") Elements.Add(BlobElement(Blob, EmbeddedBytes));
            Elements.Add(BlobElement(Id(99), new byte[EmbeddedBytes.Length * 4]));
        }

        public GenericPartitionGraphSnapshot Graph(GenericGraphLimits? limits = null) =>
            GenericPartitionGraphSnapshot.Create(Elements, Index, limits);

        private static void Map(BinaryWriterEx writer, ExGuid target)
        {
            target.Serialize(writer);
            Mapping(target).Serialize(writer);
        }

        private static void Root(BinaryWriterEx writer, ExGuid id, CellId cell) =>
            Record(writer, StreamObjectTypeHeaderStart.StorageManifestRootDeclare, b =>
            { id.Serialize(b); cell.Serialize(b); });

        private static DataElement Revision(ExGuid element, ExGuid head, ExGuid previous, ExGuid group,
            IEnumerable<(uint Role, ExGuid Object)> roots) =>
            Element(DataElementType.RevisionManifestDataElementData, element, writer =>
            {
                Record(writer, StreamObjectTypeHeaderStart.RevisionManifest, b => { head.Serialize(b); previous.Serialize(b); });
                foreach (var (role, obj) in roots)
                    Record(writer, StreamObjectTypeHeaderStart.RevisionManifestRootDeclare, b =>
                    { new ExGuid(role, Roles).Serialize(b); obj.Serialize(b); });
                Record(writer, StreamObjectTypeHeaderStart.RevisionManifestObjectGroupReferences, group.Serialize);
            });

        private static Item Jcid(ExGuid obj, uint jcid) => new(obj, 4, U32(jcid));
        private static DataElement BlobElement(ExGuid id, byte[] data) =>
            Element(DataElementType.ObjectDataBLOBDataElementData, id,
                w => Record(w, StreamObjectTypeHeaderStart.ObjectDataBLOB, b => b.WriteBytes(data)));
    }

    private static byte[] Props(uint[] oids, uint[] osids, uint[] contexts, params (uint Id, byte[] Value)[] props)
    {
        var writer = new BinaryWriterEx();
        bool hasCellStreams = osids.Length != 0 || contexts.Length != 0;
        uint hasContexts = contexts.Length != 0 ? 0x40000000u : 0;
        writer.WriteUInt32((uint)oids.Length | (hasCellStreams ? 0 : 0x80000000u) | hasContexts);
        foreach (var id in oids) writer.WriteUInt32(id);
        if (hasCellStreams)
        {
            writer.WriteUInt32((uint)osids.Length | hasContexts);
            foreach (var id in osids) writer.WriteUInt32(id);
        }
        if (contexts.Length != 0)
        {
            writer.WriteUInt32((uint)contexts.Length);
            foreach (var id in contexts) writer.WriteUInt32(id);
        }
        writer.WriteUInt16((ushort)props.Length);
        foreach (var prop in props) writer.WriteUInt32(prop.Id);
        foreach (var prop in props) writer.WriteBytes(prop.Value);
        return writer.ToArray();
    }

    private static byte[] Sized(byte[] bytes) => [.. U32((uint)bytes.Length), .. bytes];
    private static byte[] U32(uint value) => [(byte)value, (byte)(value >> 8), (byte)(value >> 16), (byte)(value >> 24)];
}
