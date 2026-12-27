using System.Buffers.Binary;
using System.Text;
using CellBridge.FssHttpB;
using static CellBridge.Tests.GraphFixture;
using static CellBridge.Tests.OneNoteEditFixture;

public sealed class OneNotePageVersionTests
{
    private const string SectionName = "SyntheticVersion.one", TocName = "Open Notebook.onetoc2";
    private const string PageTitle = "Synthetic page versions";
    private const string DraftText = "Unlinked draft", PriorText = "Prior version body", CurrentText = "Current page body";
    private const uint ContentChildren = 0x24001C1F, ElementChildren = 0x24001C20;
    private const uint VersionHistoryGraphSpaceContextNodes = 0x3400347B, HasVersionPages = 0x08003462;
    // MS-ONE 2.2.86–87 gives both links the same single-context array shape.
    // The property table lists the manifest key only. Use it on the proxy as a fixture assumption.
    private const uint VersionContextNodes = VersionHistoryGraphSpaceContextNodes;
    private const uint UnicodeText = 0x1C001C22, CachedTitle = 0x1C001CF3, Modified = 0x18001D77, Author = 0x20001D79;
    private const uint ManagementIdentity = 0x1C001C30, TopologyCreated = 0x18001C65, Created = 0x14001D09;
    private static readonly Guid FileId = new("A37200D6-8C90-4910-839D-29CCF2925595");
    private static readonly Guid NotebookId = new("6D75E9E1-44C7-413C-86A1-BC3FC8314E1A");
    private static readonly ExGuid HistoryContext = new(1, new("7111497F-1B6B-4209-9491-C98B04CF4C5A"));
    private static readonly DateTime PriorDate = new(2025, 1, 15, 12, 0, 0, DateTimeKind.Utc);
    private static readonly DateTime CurrentDate = PriorDate.AddDays(1);
    private static readonly ExGuid DraftRevision = Id(101), CurrentRevision = Id(102), PriorRevision = Id(103);
    private static readonly ExGuid PageManifest = Id(21), PageMetadata = Id(22), RevisionMetadata = Id(23);
    private static readonly ExGuid PageNode = Id(24), Outline = Id(25), Paragraph = Id(26), Text = Id(27), AuthorObject = Id(28);

    [Theory]
    [InlineData(FsshttpbSerializationProfile.Current)]
    [InlineData(FsshttpbSerializationProfile.SharePoint13_11)]
    public void OnlinePackageFollowsHistoryProxyToThePriorPageContext(FsshttpbSerializationProfile profile)
    {
        var fixture = new Section();
        var graph = fixture.ReadGraph();
        var writer = new BinaryWriterEx();
        new DataElementPackage { DataElements = graph.Elements.ToList() }.Serialize(writer, profile);
        var reader = new BinaryReaderEx(writer.ToArray());
        var package = DataElementPackage.Deserialize(reader);
        Assert.Equal(0, reader.Remaining);

        var store = OneNoteOnlineStore.Read(GenericPartitionGraphSnapshot.Create(package.DataElements, graph.StorageIndex));
        AssertPageVersions(store, fixture);
        Assert.Equal(DraftRevision, store.Graph.ReadRevisionMetadata(CurrentRevision).BaseRevision);
        Assert.Equal(DraftRevision, store.Graph.ReadRevisionMetadata(PriorRevision).BaseRevision);
        var required = store.Graph.GetRequiredElements(fixture.Page);
        Assert.Contains(fixture.HistoryManifest, required);
        Assert.Contains(fixture.PriorManifest, required);
    }

    [Fact]
    public void StandaloneRoundTripPreservesExplicitPageVersions()
    {
        var fixture = new Section();
        var online = OneNoteOnlineStore.Read(fixture.ReadGraph());
        byte[] section = OneNoteStandaloneWriter.Write(online);
        var imported = OneNoteOnlineStore.Read(OneNoteStandaloneReader.Read(section, SectionName), OneNoteOnlineReadProfile.OneDrive);

        Assert.Equal(online.Header, imported.Header);
        AssertPageVersions(imported, fixture);
        Assert.DoesNotContain(ReadMappings(imported.Graph), mapping => DraftRevision.Equals(mapping.Revision));
        Assert.Equal(-1, section.AsSpan().IndexOf(Encoding.Unicode.GetBytes(DraftText)));

        var toc = OneNoteOnlineStore.Read(OneNoteOnlineFactory.CreateTableOfContents(TocName, [new(SectionName, FileId)], NotebookId));
        byte[] tocBytes = OneNoteStandaloneWriter.Write(toc);
        var importedToc = OneNoteOnlineStore.Read(OneNoteStandaloneReader.Read(tocBytes, TocName), OneNoteOnlineReadProfile.OneDrive);
        Assert.Equal(imported.Header.AncestorFileId, importedToc.Header.FileId);
        var entryId = Assert.Single(Data(importedToc, importedToc.DataCell, importedToc.ContentRoot, 0x00020001).ObjectReferences);
        var entry = ReadProperties(importedToc, importedToc.DataCell, Data(importedToc, importedToc.DataCell, entryId, 0x00020001));
        Assert.Equal(imported.Header.FileId, new Guid(entry[0x1C001D94].Span));
        Assert.Equal(SectionName + '\0', Encoding.Unicode.GetString(entry[0x1C001D6B].Span));

        // Opt in to writing the same fixtures validated above for desktop use.
        if (Environment.GetEnvironmentVariable("CELLBRIDGE_SYNTHETIC_VERSION_EXPORT") is { Length: > 0 } output)
        {
            Directory.CreateDirectory(output);
            File.WriteAllBytes(Path.Combine(output, SectionName), section);
            File.WriteAllBytes(Path.Combine(output, TocName), tocBytes);
        }
    }

    [Fact]
    public void ReferencedPriorContextMustBeAvailableBeforeExport()
    {
        var fixture = new Section(omitPriorCell: true);
        Assert.Contains("Unresolved object cell reference", Assert.Throws<InvalidDataException>(() => fixture.ReadGraph()).Message);

        var graph = fixture.ReadGraph(online: true);
        Assert.Throws<InvalidDataException>(() => OneNoteOnlineStore.Read(graph));
        var store = OneNoteOnlineStore.Read(graph, OneNoteOnlineReadProfile.OneDrive);
        Assert.Equal(fixture.Prior, Assert.Single(store.PendingCells));
        Assert.Contains("waiting for referenced child cells",
            Assert.Throws<InvalidDataException>(() => OneNoteStandaloneWriter.Write(store)).Message);
    }

    [Fact]
    public void PriorContextCannotMoveToAnotherObjectSpace()
    {
        var fixture = new Section(priorInOtherSpace: true);
        Assert.Contains("requires the target's default context",
            Assert.Throws<InvalidDataException>(() => OneNoteOnlineStore.Read(fixture.ReadGraph())).Message);
    }

    private static void AssertPageVersions(OneNoteOnlineStore store, Section fixture)
    {
        var graph = store.Graph;
        var section = Data(store, store.DataCell, store.ContentRoot, 0x00060007);
        var series = Data(store, store.DataCell, Assert.Single(section.ObjectReferences), 0x00060008);
        var page = Assert.Single(series.CellReferences);
        Assert.Equal(fixture.Page, page);
        Assert.Equal(store.DataCell.LongId, page.LongId);
        var manifest = Data(store, page, Root(graph, page, 1), 0x00060037);
        var metadata = Data(store, page, Root(graph, page, 2), 0x00020030);
        var pageProperties = ReadProperties(store, page, metadata);
        Assert.Contains(HasVersionPages | 0x80000000u, pageProperties.Keys);
        Assert.Equal(PageTitle, Encoding.Unicode.GetString(pageProperties[CachedTitle].Span));
        Assert.Contains(VersionHistoryGraphSpaceContextNodes, ReadProperties(store, page, manifest).Keys);
        var history = Assert.Single(manifest.CellReferences);
        Assert.Equal(new CellId(HistoryContext, page.ShortId), history);

        var historyContent = Data(store, history, Root(graph, history, 1), 0x0006003C);
        _ = Data(store, history, Root(graph, history, 2), 0x00020046);
        var proxy = Data(store, history, Assert.Single(historyContent.ObjectReferences), 0x0006003D);
        var proxyProperties = ReadProperties(store, history, proxy);
        Assert.Contains(VersionContextNodes, proxyProperties.Keys);
        Assert.Equal(PriorDate.ToFileTimeUtc(), BinaryPrimitives.ReadInt64LittleEndian(proxyProperties[Modified].Span));
        var prior = Assert.Single(proxy.CellReferences);
        Assert.Equal(fixture.Prior, prior);
        Assert.Equal(page.ShortId, prior.ShortId);
        Assert.NotEqual(page.LongId, prior.LongId);
        Assert.NotEqual(history.LongId, prior.LongId);
        Assert.Equal(new[] { store.DataCell, page, history, prior }, store.DataCells);
        Assert.Empty(store.PendingCells);
        Assert.Equal(CurrentRevision, graph.GetCurrentRevision(page));
        Assert.Equal(PriorRevision, graph.GetCurrentRevision(prior));
        var priorManifest = Data(store, prior, Root(graph, prior, 1), 0x00060037);
        Assert.Empty(priorManifest.CellReferences);
        Assert.Contains(HasVersionPages, ReadProperties(store, prior, Data(store, prior, Root(graph, prior, 2), 0x00020030)).Keys);

        AssertBody(page, CurrentText, CurrentDate);
        AssertBody(prior, PriorText, PriorDate);

        void AssertBody(CellId cell, string expected, DateTime modified)
        {
            var pageManifest = Data(store, cell, Root(graph, cell, 1), 0x00060037);
            var pageContent = Data(store, cell, Assert.Single(pageManifest.ObjectReferences), 0x0006000B);
            var outline = Data(store, cell, Assert.Single(pageContent.ObjectReferences), 0x0006000C);
            var paragraph = Data(store, cell, Assert.Single(outline.ObjectReferences), 0x0006000D);
            Assert.Equal(Text, Assert.Single(paragraph.ObjectReferences)); // Same OID resolves in both revisions.
            var richText = Data(store, cell, Text, 0x0006000E);
            Assert.Equal(expected, Encoding.Unicode.GetString(ReadProperties(store, cell, richText)[UnicodeText].Span));
            var revision = Data(store, cell, Root(graph, cell, 4), 0x00020044);
            Assert.Equal(modified.ToFileTimeUtc(), BinaryPrimitives.ReadInt64LittleEndian(ReadProperties(store, cell, revision)[Modified].Span));
        }
    }

    private static ExGuid Root(GenericPartitionGraphSnapshot graph, CellId cell, uint role) =>
        Assert.Single(graph.GetRevisionRoots(cell), root => root.Root.Value == role).Object;

    private static ObjectGroupObject Data(OneNoteOnlineStore store, CellId cell, ExGuid id, uint jcid)
    {
        var partitions = store.Graph.GetObjectPartitions(cell, id);
        Assert.Equal(jcid, BinaryPrimitives.ReadUInt32LittleEndian(Assert.Single(partitions, p => p.Declaration.PartitionId == 4).Content));
        return Assert.Single(partitions, p => p.Declaration.PartitionId == 1);
    }

    private static Dictionary<uint, ReadOnlyMemory<byte>> ReadProperties(OneNoteOnlineStore store, CellId cell, ObjectGroupObject obj)
    {
        int budget = 32;
        var properties = new Dictionary<uint, ReadOnlyMemory<byte>>();
        OneNotePropertySet.Validate(obj, cell, store.DataCell.LongId, ref budget, properties);
        return properties;
    }

    private sealed class Section
    {
        private readonly List<DataElement> _elements;
        private readonly ExGuid _index;
        public readonly CellId Page, Prior;
        public readonly ExGuid HistoryManifest = Id(124), PriorManifest = Id(125);

        public Section(bool omitPriorCell = false, bool priorInOtherSpace = false)
        {
            var online = OneNoteOnlineStore.Read(OneNoteOnlineFactory.CreateSection(SectionName, FileId, NotebookId));
            var mappings = ReadMappings(online.Graph).ToList();
            _elements = online.Graph.Elements.ToList();
            _index = online.Graph.StorageIndex;
            _elements.RemoveAll(element => element.DataElementExtendedGuid.Equals(_index));
            Page = new(online.DataCell.LongId, Id(10));
            var history = new CellId(HistoryContext, Page.ShortId);
            Prior = new(Id(11), priorInOtherSpace ? Id(12) : Page.ShortId);
            ExGuid series = Id(20), historyContent = Id(29), historyMetadata = Id(30), proxy = Id(31);

            var sectionGroup = Group(Id(131),
                new Item(online.ContentRoot, 1, Properties([series], [],
                    (ElementChildren, U32(1)), (ManagementIdentity, GuidAtom(FileId)), (TopologyCreated, Timestamp(PriorDate))), [series]),
                Jcid(series, 0x00060008),
                new Item(series, 1, Properties([], [Page], (0x2C001D63, U32(1)),
                    (ManagementIdentity, GuidAtom(new Guid("617E2E9F-FEB6-440D-859B-0A35DB86AB64"))),
                    (TopologyCreated, Timestamp(PriorDate))), Cells: [Page]));
            AddRevision(Id(100), online.Graph.GetCurrentRevision(online.DataCell), sectionGroup);
            Bind(online.DataCell, Id(121), Id(100));

            (uint Role, ExGuid Object)[] pageRoots = [(1, PageManifest), (2, PageMetadata), (4, RevisionMetadata)];
            var draft = Group(Id(132),
                Jcid(PageManifest, 0x00060037), Child(PageManifest, ContentChildren, PageNode),
                Jcid(PageMetadata, 0x00020030), PageInfo(hasVersions: false),
                Jcid(RevisionMetadata, 0x00020044), RevisionInfo(PriorDate.AddDays(-1)),
                Jcid(AuthorObject, 0x00120001), AuthorName(),
                Jcid(PageNode, 0x0006000B), Child(PageNode, ElementChildren, Outline),
                Jcid(Outline, 0x0006000C), Child(Outline, ElementChildren, Paragraph),
                Jcid(Paragraph, 0x0006000D),
                new Item(Paragraph, 1, Properties([Text], [], (ContentChildren, U32(1)), (Created, U32(Time32(PriorDate)))), [Text]),
                Jcid(Text, 0x0006000E), Body(DraftText));
            AddRevision(DraftRevision, ExGuid.Null, draft, pageRoots);

            var current = Group(Id(133),
                new Item(PageManifest, 1, WithContext(PageNode, history, VersionHistoryGraphSpaceContextNodes,
                    (ContentChildren, U32(1))), [PageNode], Cells: [history]),
                PageInfo(hasVersions: true), RevisionInfo(CurrentDate), Body(CurrentText));
            AddRevision(CurrentRevision, DraftRevision, current, pageRoots);
            Bind(Page, Id(123), CurrentRevision);

            var historyGroup = Group(Id(134),
                Jcid(historyContent, 0x0006003C), Child(historyContent, ElementChildren, proxy),
                Jcid(historyMetadata, 0x00020046), new Item(historyMetadata, 1, Properties([], [], SchemaProperties)),
                Jcid(proxy, 0x0006003D),
                Jcid(AuthorObject, 0x00120001), AuthorName(),
                new Item(proxy, 1, WithContext(AuthorObject, Prior, VersionContextNodes,
                    (Modified, Timestamp(PriorDate)), (Author, []), (Created, U32(Time32(PriorDate)))),
                    [AuthorObject], Cells: [Prior]));
            AddRevision(Id(104), ExGuid.Null, historyGroup, (1, historyContent), (2, historyMetadata));
            Bind(history, HistoryManifest, Id(104));

            AddRevision(PriorRevision, DraftRevision, Group(Id(135), RevisionInfo(PriorDate), Body(PriorText)), pageRoots);
            if (!omitPriorCell) Bind(Prior, PriorManifest, PriorRevision);
            _elements.Add(Index(_index, mappings));

            void AddRevision(ExGuid revision, ExGuid dependency, DataElement group, params (uint Role, ExGuid Object)[] roots)
            {
                var record = Revision(Id(revision.Value + 40), revision, dependency, group.DataElementExtendedGuid, roots);
                _elements.AddRange([record, group]);
                mappings.Add(RevisionMapping(revision, record));
            }

            void Bind(CellId cell, ExGuid manifestId, ExGuid revision)
            {
                var manifest = Cell(manifestId, revision);
                _elements.Add(manifest);
                mappings.RemoveAll(mapping => cell.Equals(mapping.Cell));
                mappings.Add(CellMapping(cell, manifest));
            }
        }

        public GenericPartitionGraphSnapshot ReadGraph(bool online = false) => online
            ? GenericPartitionGraphSnapshot.CreateOnline(_elements, _index)
            : GenericPartitionGraphSnapshot.Create(_elements, _index);

        private static readonly (uint, byte[])[] SchemaProperties = [(0x14001D82, U32(0x28)), (0x1400348B, U32(0x28))];

        private static Item Jcid(ExGuid id, uint jcid) => new(id, 4, U32(jcid));
        private static Item Child(ExGuid id, uint property, ExGuid child) =>
            new(id, 1, Properties([child], [], (property, U32(1))), [child]);
        private static Item Body(string text) => new(Text, 1, Properties([], [], (UnicodeText, Atom(text))));
        private static Item AuthorName() => new(AuthorObject, 1, Properties([], [], (0x1C001D75, Atom("Synthetic Author"))));
        private static Item RevisionInfo(DateTime timestamp) => new(RevisionMetadata, 1,
            Properties([AuthorObject], [], (Modified, Timestamp(timestamp)), (Author, [])), [AuthorObject]);
        private static Item PageInfo(bool hasVersions) => new(PageMetadata, 1, Properties([], [],
        [
            .. SchemaProperties,
            (ManagementIdentity, GuidAtom(PageMetadata.Guid)), (TopologyCreated, Timestamp(PriorDate)),
            (CachedTitle, Atom(PageTitle)), (hasVersions ? HasVersionPages | 0x80000000u : HasVersionPages, []),
        ]));

        private static byte[] GuidAtom(Guid id) => [.. U32(16), .. id.ToByteArray()];
        private static byte[] Timestamp(DateTime date) => BitConverter.GetBytes(date.ToFileTimeUtc());
        private static uint Time32(DateTime date) => (uint)(date - new DateTime(1980, 1, 1, 0, 0, 0, DateTimeKind.Utc)).TotalSeconds;

        private static byte[] WithContext(ExGuid child, CellId context, uint contextProperty, params (uint Property, byte[] Value)[] props)
        {
            var writer = new BinaryWriterEx();
            writer.WriteUInt32(0x40000001); // One OID and an extended stream.
            writer.WriteUInt32(0x100 | child.Value);
            writer.WriteUInt32(0x40000000); // Empty OSID stream.
            writer.WriteUInt32(1);
            writer.WriteUInt32(0x200 | context.LongId.Value);
            writer.WriteUInt16((ushort)(props.Length + 1));
            writer.WriteUInt32(contextProperty);
            foreach (var (property, _) in props) writer.WriteUInt32(property);
            writer.WriteUInt32(1); // One ContextID for the property.
            foreach (var (_, value) in props) writer.WriteBytes(value);
            return writer.ToArray();
        }
    }
}
