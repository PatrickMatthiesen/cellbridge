using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;
using CellBridge.FssHttpB;
using static CellBridge.FssHttpB.StreamObjectTypeHeaderStart;
using static CellBridge.Tests.GraphFixture;

public sealed class OneNoteStandaloneWriterTests
{
    private static readonly Guid Roles = new("4A3717F8-1C14-49E7-9526-81D942DE1741");
    private static readonly Guid FileId = new("8DFAB807-A83A-4AC0-9393-E1DD0691CFB8");
    private static readonly Guid Ancestor = new("E2FA6D4F-08F1-4E6B-B156-0EDFB16FB083");
    private static readonly ExGuid HistoryContext = new(1, new("7111497F-1B6B-4209-9491-C98B04CF4C5A"));
    private const string CurrentText = "Text snapshot \u2603 \U0001F4DD";
    private const string SupersededText = "Superseded text";
    private const string UnrootedText = "Unrooted object";

    [Fact]
    public void EmptySectionUsesItsOnlineFileAndRootIdentities()
    {
        var online = OneNoteOnlineStore.Read(OneNoteOnlineFactory.CreateSection("Example.one", FileId, Ancestor));
        var file = new OfflineFile(OneNoteStandaloneWriter.Write(online));

        Assert.Equal(new Guid("7B5C52E4-D88C-4DA7-AEB1-5378D02996D3"), file.Guid(0));
        Assert.Equal(FileId, file.Guid(16));
        Assert.Equal(new Guid("109ADD3F-911B-49F5-A5D0-1791EDC8AED8"), file.Guid(48));
        Assert.Equal(0x2Au, file.UInt32(64));
        Assert.Equal(Ancestor, file.Guid(128));
        Assert.Equal(0xCEBE8422u, file.UInt32(144));
        Assert.Equal(online.DataCell.ShortId, file.RootSpace());

        var manifest = file.Space(online.DataCell.ShortId);
        Assert.Equal(online.Graph.GetCurrentRevision(online.DataCell), ExId(One(0x01E, manifest).Body));
        Assert.Equal(ExGuid.Null, ExId(One(0x01E, manifest).Body.AsSpan(20)));
        Assert.Contains(manifest, node => node.Id == 0x05A && ExId(node.Body).Equals(online.ContentRoot));
        var group = file.List(One(0x0B0, manifest));
        Assert.Equal(new uint[] { 0x00060007, 0x00020031 }, group.Where(n => n.Id == 0x0A4).Select(n => U32(n.Body, 16)));
        Assert.Equal(0x1134B892u, U32(One(0x084, manifest).Body, 20)); // IEEE CRC32 of two little-endian 1s.
        file.CheckTransaction();
    }

    [Fact]
    public void TocPreservesEntryOrderAndUsesLinkedNodeListFragments()
    {
        var entries = Enumerable.Range(1, 180).Select(i => new OneNoteOnlineSectionEntry($"Section {i}.one",
            new Guid(i, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0))).ToArray();
        var online = OneNoteOnlineStore.Read(OneNoteOnlineFactory.CreateTableOfContents("Index.onetoc2", entries, FileId));
        var file = new OfflineFile(OneNoteStandaloneWriter.Write(online));

        Assert.Equal(new Guid("43FF2FA1-EFD9-4C76-9EE2-10EA5722765F"), file.Guid(0));
        Assert.Equal(0x1Bu, file.UInt32(64));
        var manifest = file.Space(file.RootSpace());
        Assert.Contains(manifest, n => n.Id == 0x01B);
        Assert.DoesNotContain(manifest, n => n.Id == 0x0B0);
        var table = GuidTable(manifest);
        uint rootId = U32(One(0x059, manifest).Body);
        Assert.Equal(online.ContentRoot, Resolve(rootId, table));
        var declarations = manifest.Where(n => n.Id == 0x02D).ToDictionary(n => U32(n.Body, 12));
        var rootDeclaration = declarations[rootId];
        Assert.Equal(1u, U32(rootDeclaration.Body, 18)); // TOC fHasOidReferences bit.
        var rootProps = file.Chunk(rootDeclaration);
        Assert.Equal(0x80000000u | (uint)entries.Length, U32(rootProps));
        for (int i = 0; i < entries.Length; i++)
        {
            var child = file.Chunk(declarations[U32(rootProps, 4 + 4 * i)]);
            Assert.Equal(0x80000000u, U32(child));
            Assert.Equal(entries[i].FileId, new Guid(child.AsSpan(22, 16)));
            Assert.Equal((uint)i + 1, U32(child, 38));
            int size = (int)U32(child, 42);
            Assert.Equal(entries[i].FileName + '\0', Encoding.Unicode.GetString(child.AsSpan(46, size)));
        }
        file.CheckTransaction();
        Assert.True(file.HasLinkedFragments);
    }

    [Fact]
    public void TextSectionPreservesRootedCurrentObjectsAndContextReferences()
    {
        var online = SectionWithText();
        var file = new OfflineFile(OneNoteStandaloneWriter.Write(online));
        var section = file.List(One(0x0B0, file.Space(file.RootSpace())));
        var series = file.Chunk(Object(Id(111), section));
        Assert.Equal(0u, U32(series)); // An OSID stream follows the empty OID stream.
        Assert.Equal(Id(112), Resolve(U32(series, 8), GuidTable(section)));

        var page = file.Space(Id(112));
        var defaultGroup = file.List(page.First(n => n.Id == 0x0B0));
        var pageManifest = file.Chunk(Object(Id(113), defaultGroup));
        Assert.Equal(0x40000001u, U32(pageManifest));
        Assert.Equal(0x40000000u, U32(pageManifest, 8)); // Empty OSID stream.
        Assert.Equal(1u, U32(pageManifest, 12));
        Assert.Equal(HistoryContext, Resolve(U32(pageManifest, 16), GuidTable(defaultGroup)));
        Assert.Equal(HistoryContext, ExId(One(0x01F, page).Body.AsSpan(46)));

        var declaration = Object(Id(119), defaultGroup);
        var text = file.Chunk(declaration);
        Assert.Equal(0x80000003u, U32(text));
        Assert.Equal(Id(120), Resolve(U32(text, 4), GuidTable(defaultGroup)));
        Assert.Equal(0u, U32(text, 8));
        Assert.Equal(U32(text, 4), U32(text, 12));
        Assert.Equal(CurrentText, Encoding.Unicode.GetString(text.AsSpan(30, (int)U32(text, 26))));

        var style = Object(Id(120), defaultGroup);
        Assert.Equal(0x0C4u, style.Id);
        Assert.Equal(1, style.Body[21]); // The two slots have a single referring object.
        Assert.Equal(MD5.HashData(file.Chunk(style)), style.Body[22..]);
        Assert.DoesNotContain(defaultGroup.Where(n => n.Id is 0x0A4 or 0x0C4),
            n => Resolve(U32(n.Body, 12), GuidTable(defaultGroup)).Equals(Id(121)));
        Assert.Equal(-1, file.Bytes.AsSpan().IndexOf(Encoding.Unicode.GetBytes(SupersededText)));
        Assert.Equal(-1, file.Bytes.AsSpan().IndexOf(Encoding.Unicode.GetBytes(UnrootedText)));
        file.CheckTransaction();
    }

    [Theory]
    [InlineData(true, false, "file data objects")]
    [InlineData(false, true, "CompactID range")]
    public void RejectsUnsupportedRootedObjects(bool attachment, bool oversizedId, string description)
    {
        var online = SectionWithText(attachment, oversizedId);
        Assert.Contains(description, Assert.Throws<NotSupportedException>(() => OneNoteStandaloneWriter.Write(online)).Message);
    }

    private static OneNoteOnlineStore SectionWithText(bool attachment = false, bool oversizedId = false)
    {
        var graph = OneNoteOnlineFactory.CreateSection("Example.one", FileId, Ancestor);
        var store = OneNoteOnlineStore.Read(graph);
        var elements = graph.Elements.ToList();
        var index = elements.Single(e => e.DataElementExtendedGuid.Equals(graph.StorageIndex));
        var mappings = StorageIndexPatch.Read(index).ToList();
        var section = store.DataCell;
        var page = new CellId(section.LongId, Id(112));
        var history = new CellId(HistoryContext, page.ShortId);

        ExGuid series = Id(111), manifest = Id(113), meta = Id(114), version = Id(115), pageNode = Id(116),
            outline = Id(117), outlineElement = Id(118), text = Id(119), style = Id(oversizedId ? 256u : 120u),
            unrooted = Id(121);
        var oldSection = graph.GetCurrentRevision(section);
        var sectionManifest = mappings.Single(m => section.Equals(m.Cell)).Target;
        elements.RemoveAll(e => e.DataElementExtendedGuid.Equals(sectionManifest));
        Add(section, sectionManifest, Id(201), oldSection, [],
            new(store.ContentRoot, 1, Props([0xBB01], [], [], (0x24001C20, Num(1))), [series]),
            Jcid(series, 0x00060008),
            new(series, 1, Props([], [0xC101], [], (0x2C001D63, Num(1))), Cells: [page]));

        ExGuid baseRevision = Id(202), currentRevision = Id(203), pageCellManifest = Id(204);
        List<Item> basePage =
        [
            Jcid(manifest, 0x00060037),
            new(manifest, 1, Props([0xBB01], [], [0xDD02], (0x24001C1F, Num(1)), (0x3400347B, Num(1))), [pageNode], Cells: [history]),
            Jcid(meta, 0x00020030), new(meta, 1, Props([], [], [], (0x1C001CF3, Atom("Example page")))),
            Jcid(version, 0x00020044), new(version, 1, Props([], [], [])),
            Jcid(pageNode, 0x0006000B), new(pageNode, 1, Props([0x111], [], [], (0x24001C20, Num(1))), [outline]),
            Jcid(outline, 0x0006000C), new(outline, 1, Props([0x111], [], [], (0x24001C20, Num(1))), [outlineElement]),
            Jcid(outlineElement, 0x0006000D), new(outlineElement, 1, Props([0x111], [], [], (0x24001C1F, Num(1))), [text]),
            Jcid(text, 0x0006000E), new(text, 1, Props([], [], [], (0x1C001C22, Atom(SupersededText)))),
            Jcid(style, attachment ? 0x00080036u : 0x0012004Du),
            new(style, 1, attachment ? Props([], [], [], (0x1C00343E, [.. Num(16), .. FileId.ToByteArray()]),
                (0x0800343D, []), (0x1C003424, Atom(".bin"))) : Props([], [], [], (0x88001C04, [])), []),
            Jcid(unrooted, 0x0006000E), new(unrooted, 1, Props([], [], [], (0x1C001C22, Atom(UnrootedText)))),
        ];
        if (attachment)
        {
            basePage.Add(new(style, 2, [], Blob: Id(140)));
            elements.Add(Element(DataElementType.ObjectDataBLOBDataElementData, Id(140),
                w => Record(w, ObjectDataBLOB, b => b.WriteBytes([1, 2, 3]))));
        }
        Add(page, pageCellManifest, baseRevision, ExGuid.Null, [(1, manifest), (2, meta), (4, version)], basePage.ToArray());
        elements.RemoveAll(e => e.DataElementExtendedGuid.Equals(pageCellManifest));
        Add(page, pageCellManifest, currentRevision, baseRevision, [],
            new Item(text, 1, Props([0xD501, 0, 0xD501], [], [], (0x1C001C22, Atom(CurrentText)),
                (0x24003ABC, Num(3))), [style, ExGuid.Null, style]));

        Add(history, Id(205), Id(206), ExGuid.Null, [(1, Id(130)), (2, Id(131))],
            Jcid(Id(130), 0x0006003C), new(Id(130), 1, Props([], [], [], (0x24001C20, Num(0)))),
            Jcid(Id(131), 0x00020046), new(Id(131), 1, Props([], [], [])));

        index.Data = StorageIndexPatch.Serialize(mappings);
        return OneNoteOnlineStore.Read(GenericPartitionGraphSnapshot.Create(elements, graph.StorageIndex));

        void Add(CellId cell, ExGuid cellElement, ExGuid revision, ExGuid dependency,
            (uint Role, ExGuid Id)[] roots, params Item[] partitions)
        {
            var groupId = Id(revision.Value + 100);
            var revElement = Id(revision.Value + 200);
            if (!mappings.Any(m => cell.Equals(m.Cell)))
                mappings.Add(new(StorageIndexCellMapping, null, cell, cellElement, Mapping(cellElement)));
            mappings.Add(new(StorageIndexRevisionMapping, revision, null, revElement, Mapping(revElement)));
            elements.Add(Element(DataElementType.CellManifestDataElementData, cellElement,
                w => Record(w, CellManifestCurrentRevision, revision.Serialize)));
            elements.Add(Element(DataElementType.RevisionManifestDataElementData, revElement, w =>
            {
                Record(w, RevisionManifest, b => { revision.Serialize(b); dependency.Serialize(b); });
                foreach (var (role, id) in roots)
                    Record(w, RevisionManifestRootDeclare, b => { new ExGuid(role, Roles).Serialize(b); id.Serialize(b); });
                Record(w, RevisionManifestObjectGroupReferences, groupId.Serialize);
            }));
            elements.Add(Group(groupId, partitions));
        }
    }

    private static Item Jcid(ExGuid id, uint jcid) => new(id, 4, Num(jcid));
    private static byte[] Num(uint value) => BitConverter.GetBytes(value);
    private static byte[] Atom(string text)
    {
        byte[] bytes = Encoding.Unicode.GetBytes(text);
        return [.. Num((uint)bytes.Length), .. bytes];
    }

    private static byte[] Props(uint[] oids, uint[] osids, uint[] contexts, params (uint Property, byte[] Value)[] props)
    {
        var w = new BinaryWriterEx();
        uint contextFlag = contexts.Length != 0 ? 0x40000000u : 0;
        bool hasCells = osids.Length != 0 || contexts.Length != 0;
        w.WriteUInt32((uint)oids.Length | (hasCells ? contextFlag : 0x80000000u));
        foreach (uint oid in oids) w.WriteUInt32(oid);
        if (hasCells)
        {
            w.WriteUInt32((uint)osids.Length | contextFlag);
            foreach (uint osid in osids) w.WriteUInt32(osid);
            if (contextFlag != 0)
            {
                w.WriteUInt32((uint)contexts.Length);
                foreach (uint context in contexts) w.WriteUInt32(context);
            }
        }
        w.WriteUInt16((ushort)props.Length);
        foreach (var prop in props) w.WriteUInt32(prop.Property);
        foreach (var prop in props) w.WriteBytes(prop.Value);
        return w.ToArray();
    }

    private static Dictionary<uint, Guid> GuidTable(IEnumerable<FileNode> nodes) => nodes.Where(n => n.Id == 0x024)
        .ToDictionary(n => U32(n.Body), n => new Guid(n.Body.AsSpan(4, 16)));
    private static ExGuid Resolve(uint compact, Dictionary<uint, Guid> guids) => new(compact & 0xFF, guids[compact >> 8]);
    private static FileNode Object(ExGuid id, List<FileNode> nodes)
    {
        var table = GuidTable(nodes);
        return Assert.Single(nodes, n => n.Id is 0x0A4 or 0x0C4 && Resolve(U32(n.Body, 12), table).Equals(id));
    }
    private static FileNode One(uint id, List<FileNode> nodes) => Assert.Single(nodes, n => n.Id == id);
    private static uint U32(ReadOnlySpan<byte> b, int offset = 0) => BinaryPrimitives.ReadUInt32LittleEndian(b[offset..]);
    private static ulong U64(ReadOnlySpan<byte> b, int offset = 0) => BinaryPrimitives.ReadUInt64LittleEndian(b[offset..]);
    private static ExGuid ExId(ReadOnlySpan<byte> b) => new(U32(b, 16), new Guid(b[..16]));

    private sealed record FileNode(uint Id, uint BaseType, byte[] Body);

    private sealed class OfflineFile(byte[] bytes)
    {
        public byte[] Bytes => bytes;
        public bool HasLinkedFragments { get; private set; }
        public Guid Guid(int offset) => new(bytes.AsSpan(offset, 16));
        public uint UInt32(int offset) => U32(bytes, offset);
        public byte[] Chunk(FileNode node) => Slice(node.Body);
        public List<FileNode> List(FileNode node) => ReadList(node.Body, out _);
        public ExGuid RootSpace() => ExId(One(0x004, ReadList(bytes.AsSpan(172), out _)).Body);

        public List<FileNode> Space(ExGuid id)
        {
            var root = ReadList(bytes.AsSpan(172), out _);
            var reference = Assert.Single(root, n => n.Id == 0x008 && ExId(n.Body.AsSpan(12)).Equals(id));
            var space = List(reference);
            Assert.Equal(id, ExId(One(0x00C, space).Body));
            return List(One(0x010, space));
        }

        public void CheckTransaction()
        {
            Assert.Equal((ulong)bytes.Length, U64(bytes, 196));
            Assert.Equal(1u, UInt32(96));
            var declared = new SortedDictionary<uint, uint>();
            Visit(ReadList(bytes.AsSpan(172), out uint listId), listId);
            var log = Slice(bytes.AsSpan(160));
            int pos = 0;
            foreach (var (id, count) in declared)
            {
                Assert.Equal(id, U32(log, pos));
                Assert.Equal(count, U32(log, pos + 4));
                pos += 8;
            }
            Assert.Equal(1u, U32(log, pos));
            Assert.Equal(log.Length - 20, pos);

            void Visit(List<FileNode> nodes, uint id)
            {
                declared.Add(id, (uint)nodes.Count);
                foreach (var n in nodes.Where(n => n.BaseType == 2)) Visit(ReadList(n.Body, out uint childId), childId);
            }
        }

        private List<FileNode> ReadList(ReadOnlySpan<byte> reference, out uint id)
        {
            var nodes = new List<FileNode>();
            uint sequence = 0;
            id = 0;
            while (true)
            {
                var part = Slice(reference);
                Assert.Equal(0xA4567AB1F5F7F4C4ul, U64(part));
                Assert.Equal(0x8BC215C38233BA4Bul, U64(part, part.Length - 8));
                if (sequence == 0) id = U32(part, 8);
                Assert.Equal(id, U32(part, 8));
                Assert.Equal(sequence++, U32(part, 12));
                for (int at = 16; at < part.Length - 20;)
                {
                    uint header = U32(part, at);
                    Assert.NotEqual(0u, header >> 31);
                    uint nodeId = header & 0x3FF;
                    int size = (int)((header >> 10) & 0x1FFF);
                    Assert.InRange(size, 4, part.Length - 20 - at);
                    if (nodeId != 0xFF) nodes.Add(new(nodeId, (header >> 27) & 0xF, part[(at + 4)..(at + size)]));
                    at += size;
                }
                reference = part.AsSpan(part.Length - 20, 12);
                if (U64(reference) == ulong.MaxValue) return nodes;
                Assert.Equal(0xFFu, U32(part, part.Length - 24) & 0x3FF);
                HasLinkedFragments = true;
            }
        }

        private byte[] Slice(ReadOnlySpan<byte> reference) => bytes.AsSpan(checked((int)U64(reference)),
            checked((int)U32(reference, 8))).ToArray();
    }
}
