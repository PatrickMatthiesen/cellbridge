using System.Buffers.Binary;
using System.Text;
using CellBridge.FssHttpB;

public sealed class OneNoteStandaloneReaderTests
{
    private static readonly Guid FileId = new("A2C0DEFE-B4EC-487F-9090-CEDAC482F7D6");
    private static readonly Guid Ancestor = new("9B095C55-66A5-4855-831D-3E82099B61FE");

    [Fact]
    public void SectionRoundTripKeepsHeaderAndRootIdentities()
    {
        const string name = "Example.one";
        var original = OneNoteOnlineStore.Read(OneNoteOnlineFactory.CreateSection(name, FileId, Ancestor));
        var graph = OneNoteStandaloneReader.Read(OneNoteStandaloneWriter.Write(original), name);
        var imported = OneNoteOnlineStore.Read(graph, OneNoteOnlineReadProfile.OneDrive);

        Assert.Equal(original.Header, imported.Header);
        Assert.Equal(original.DataCell, imported.DataCell);
        Assert.Equal(original.ContentRoot, imported.ContentRoot);
        Assert.Equal(original.Graph.GetCurrentRevision(original.DataCell), graph.GetCurrentRevision(imported.DataCell));
        Assert.Empty(imported.PendingCells);
    }

    [Fact]
    public void FragmentedTocRoundTripPreservesEntryOrderAndFileIdentities()
    {
        const string name = "Notebook.onetoc2";
        var entries = Enumerable.Range(1, 180).Select(i =>
            new OneNoteOnlineSectionEntry($"Section {i}.one", new Guid(i, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0))).ToArray();
        var original = OneNoteOnlineStore.Read(OneNoteOnlineFactory.CreateTableOfContents(name, entries, FileId));
        var graph = OneNoteStandaloneReader.Read(OneNoteStandaloneWriter.Write(original), name);
        var imported = OneNoteOnlineStore.Read(graph, OneNoteOnlineReadProfile.OneDrive);

        Assert.Equal(original.Header, imported.Header);
        var objects = graph.GetObjects(imported.DataCell).Where(obj => obj.Declaration.PartitionId == 1)
            .ToDictionary(obj => obj.ObjectGuid);
        var root = objects[imported.ContentRoot];
        Assert.Equal(entries.Length, root.ObjectReferences.Count);
        for (int i = 0; i < entries.Length; i++)
        {
            var data = objects[root.ObjectReferences[i]].Content.AsSpan();
            Assert.Equal(entries[i].FileId, new Guid(data.Slice(22, 16)));
            Assert.Equal((uint)i + 1, BinaryPrimitives.ReadUInt32LittleEndian(data[38..]));
            int size = BinaryPrimitives.ReadInt32LittleEndian(data[42..]);
            Assert.Equal(entries[i].FileName + '\0', Encoding.Unicode.GetString(data.Slice(46, size)));
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SelectsCommittedHeadAndResolvesTocDependencyTables(bool commitSecondRevision)
    {
        var fixture = BuildToc(commitSecondRevision: commitSecondRevision);
        var graph = OneNoteStandaloneReader.Read(fixture.Bytes, "Independent.onetoc2");
        var store = OneNoteOnlineStore.Read(graph, OneNoteOnlineReadProfile.OneDrive);

        Assert.Equal(commitSecondRevision ? Id(8) : Id(7), graph.GetCurrentRevision(store.DataCell));
        Assert.Equal(Id(1), store.ContentRoot);
        var objects = graph.GetObjects(store.DataCell).Where(obj => obj.Declaration.PartitionId == 1)
            .ToDictionary(obj => obj.ObjectGuid);
        Assert.Equal(commitSecondRevision ? [Id(3), Id(2)] : [Id(2)], objects[Id(1)].ObjectReferences.ToArray());
        Assert.Equal(0x14001CB9u, BinaryPrimitives.ReadUInt32LittleEndian(objects[Id(2)].Content.AsSpan(6)));
        Assert.Equal(42u, BinaryPrimitives.ReadUInt32LittleEndian(objects[Id(2)].Content.AsSpan(10)));
    }

    [Theory]
    [InlineData("offset", "outside the file")]
    [InlineData("checksum", "transaction checksum")]
    [InlineData("cycle", "Repeated")]
    [InlineData("dependency", "forward OneNote dependency")]
    [InlineData("table", "GUID table range")]
    [InlineData("oid", "GUID table index")]
    public void RejectsIndependentMalformedStores(string field, string reason)
    {
        var fixture = BuildToc(rootCycle: field == "cycle");
        var bytes = fixture.Bytes;
        switch (field)
        {
            case "offset":
                BinaryPrimitives.WriteUInt64LittleEndian(bytes.AsSpan(172), ulong.MaxValue);
                break;
            case "checksum":
                bytes[fixture.Log + 28] ^= 0x80;
                break;
            case "dependency":
                bytes.AsSpan(fixture.LatestRevision + 4, 20).CopyTo(bytes.AsSpan(fixture.LatestRevision + 24));
                break;
            case "table":
                BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(fixture.CopyRange + 12), 0xFFFFFF);
                break;
            case "oid":
                BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(fixture.LatestProperty + 4), 0xFFFFFE01);
                break;
        }

        Assert.Contains(reason, Assert.Throws<InvalidDataException>(() =>
            OneNoteStandaloneReader.Read(bytes, "Independent.onetoc2")).Message);
    }

    [Fact]
    public void RejectsEncryptionFileDataAndUnsupportedPropertyTypes()
    {
        const string name = "Independent.onetoc2";
        var (encrypted, _, revision, _, _) = BuildToc();
        encrypted[revision + 4 + 52] = 2;
        Assert.Contains("Encrypted", Assert.Throws<NotSupportedException>(() =>
            OneNoteStandaloneReader.Read(encrypted, name)).Message);

        var withFileData = BuildToc(fileData: true);
        Assert.Contains("file data stores", Assert.Throws<NotSupportedException>(() =>
            OneNoteStandaloneReader.Read(withFileData.Bytes, name)).Message);

        var unknown = BuildToc();
        BinaryPrimitives.WriteUInt32LittleEndian(unknown.Bytes.AsSpan(unknown.LatestProperty + 14), 0x7C001CF6);
        Assert.Contains("unsupported OneNote property wire type", Assert.Throws<NotSupportedException>(() =>
            OneNoteStandaloneReader.Read(unknown.Bytes, name)).Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void RejectsUnresolvableReferencesAndObjectCycles()
    {
        const string name = "Independent.onetoc2";
        var missing = BuildToc();
        BinaryPrimitives.WriteUInt32LittleEndian(missing.Bytes.AsSpan(missing.LatestProperty + 4), 0x702);
        Assert.Contains("Unresolved standalone OneNote object reference", Assert.Throws<InvalidDataException>(() =>
            OneNoteStandaloneReader.Read(missing.Bytes, name)).Message);

        var cycle = BuildToc();
        BinaryPrimitives.WriteUInt32LittleEndian(cycle.Bytes.AsSpan(cycle.LatestProperty + 4), 0x501);
        Assert.Contains("Cycle", Assert.Throws<InvalidDataException>(() =>
            OneNoteStandaloneReader.Read(cycle.Bytes, name)).Message);
    }

    [Fact]
    public void AppliesCallerLimitsAndRequiresMatchingFileKind()
    {
        const string name = "Independent.onetoc2";
        var bytes = BuildToc().Bytes;
        Assert.Throws<InvalidDataException>(() => OneNoteStandaloneReader.Read(bytes, "Independent.one"));
        Assert.Throws<InvalidDataException>(() => OneNoteStandaloneReader.Read(bytes[..^1], name));
        Assert.Throws<InvalidDataException>(() => OneNoteStandaloneReader.Read(bytes, name, new(MaxRevisionDepth: 1)));
        Assert.Throws<InvalidDataException>(() => OneNoteStandaloneReader.Read(bytes, name, new(MaxReferenceVisits: 2)));
        Assert.Throws<InvalidDataException>(() => OneNoteStandaloneReader.Read(bytes, name, new(MaxObjectVisits: 4)));
        Assert.Throws<InvalidDataException>(() => OneNoteStandaloneReader.Read(bytes, name, new(MaxPayloadBytes: 32)));
        Assert.Throws<InvalidDataException>(() => OneNoteStandaloneReader.Read(bytes, name, new(MaxElements: 3)));
    }

    // Independently encodes a small TOC with two transactions. The first
    // transaction declares a root and child. The second revises the root and
    // changes its local GUID indices while inheriting the first child.
    private static TocFixture BuildToc(bool commitSecondRevision = true, bool rootCycle = false, bool fileData = false)
    {
        using var buffer = new MemoryStream();
        using var writer = new BinaryWriter(buffer, Encoding.UTF8, leaveOpen: true);
        writer.Write(new byte[1024]);

        int childProperty = Position();
        writer.Write(0x80000000u);
        writer.Write((ushort)1);
        writer.Write(0x14001CB9u);
        writer.Write(42u);

        int baseProperty = Position();
        WriteRootProperty([0x202]);
        int latestProperty = Position();
        WriteRootProperty([0x703, 0x602]);

        int latestRevision = 0, copyRange = 0;
        var revisions = Fragment(18, () =>
        {
            Node(0x014, 24, () => { ExId(9); writer.Write(0u); });
            StartRevision(7);
            Node(0x059, 8, () => { writer.Write(0x101u); writer.Write(1u); });
            Node(0x021, 1, () => writer.Write((byte)0));
            TableEntry(1, 1);
            TableEntry(2, 2);
            Node(0x028);
            Declare(baseProperty, 18, 0x101, true);
            Declare(childProperty, 14, 0x202, false);
            Node(0x01C);

            latestRevision = Position();
            StartRevision(8, 7);
            Node(0x021, 1, () => writer.Write((byte)0));
            Node(0x025, 8, () => { writer.Write(1u); writer.Write(5u); });
            copyRange = Position();
            Node(0x026, 12, () => { writer.Write(2u); writer.Write(1u); writer.Write(6u); });
            TableEntry(7, 3);
            Node(0x028);
            Node(0x041, 17, () => { Chunk((latestProperty, 22)); writer.Write(0x501u); writer.Write((byte)5); }, 1);
            Declare(childProperty, 14, 0x703, false);
            Node(0x01C);
        });
        var manifest = Fragment(17, () =>
        {
            Node(0x00C, 20, () => ExId(9));
            Node(0x010, 12, () => Chunk(revisions), 2);
        });
        var root = Fragment(16, () =>
        {
            Node(0x008, 32, () => { Chunk(manifest); ExId(9); }, 2);
            Node(0x004, 20, () => ExId(9));
            if (fileData) Node(0x090, 12, () => Chunk(revisions), 2);
            if (rootCycle) Node(0x0FF);
        }, rootCycle);

        int log = Position();
        writer.Write(16u); writer.Write(rootCycle || fileData ? 3u : 2u);
        writer.Write(17u); writer.Write(2u);
        writer.Write(18u); writer.Write(10u);
        Sentinel();
        writer.Write(18u); writer.Write(19u);
        Sentinel();
        Nil();
        var transactionLog = (log, Position() - log);
        int length = Position();

        buffer.Position = 0;
        writer.Write(new Guid("43FF2FA1-EFD9-4C76-9EE2-10EA5722765F").ToByteArray());
        writer.Write(FileId.ToByteArray());
        buffer.Position = 48;
        writer.Write(new Guid("109ADD3F-911B-49F5-A5D0-1791EDC8AED8").ToByteArray());
        for (int i = 0; i < 4; i++) writer.Write(0x1Bu);
        buffer.Position = 96;
        writer.Write(commitSecondRevision ? 2u : 1u);
        buffer.Position = 160;
        Chunk(transactionLog);
        Chunk(root);
        Nil();
        writer.Write((ulong)length);
        return new(buffer.ToArray(), log, latestRevision, copyRange, latestProperty);

        int Position() => (int)buffer.Position;
        void ExId(uint id)
        {
            writer.Write(Id(id).Guid.ToByteArray());
            writer.Write(id);
        }

        void Chunk((int Offset, int Size) chunk)
        {
            writer.Write((ulong)chunk.Offset);
            writer.Write((uint)chunk.Size);
        }

        void Nil()
        {
            writer.Write(ulong.MaxValue);
            writer.Write(0u);
        }

        void Node(uint id, uint size = 0, Action? write = null, uint baseType = 0)
        {
            writer.Write(0x80000000u | (baseType << 27) | ((size + 4) << 10) | id);
            write?.Invoke();
        }

        (int Offset, int Size) Fragment(uint id, Action write, bool cycle = false)
        {
            int offset = Position();
            writer.Write(0xA4567AB1F5F7F4C4ul);
            writer.Write(id);
            writer.Write(0u);
            write();
            int size = Position() - offset + 20;
            if (cycle) Chunk((offset, size));
            else Nil();
            writer.Write(0x8BC215C38233BA4Bul);
            return (offset, size);
        }

        void StartRevision(uint id, uint? dependency = null) => Node(0x01B, 54, () =>
        {
            ExId(id);
            if (dependency is uint baseId) ExId(baseId);
            else writer.Write(new byte[20]);
            writer.Write(0ul);
            writer.Write(1u);
            writer.Write((ushort)0);
        });

        void TableEntry(uint index, uint id) => Node(0x024, 20, () =>
        {
            writer.Write(index);
            writer.Write(Id(id).Guid.ToByteArray());
        });

        void Declare(int offset, int size, uint id, bool hasOids) => Node(0x02D, 23, () =>
        {
            Chunk((offset, size));
            writer.Write(id);
            writer.Write((ushort)1);
            writer.Write(hasOids ? 1u : 0u);
            writer.Write((byte)1);
        }, 1);

        void WriteRootProperty(uint[] orderedRefs)
        {
            writer.Write(0x80000000u | (uint)orderedRefs.Length);
            foreach (uint reference in orderedRefs) writer.Write(reference);
            writer.Write((ushort)1);
            writer.Write(0x24001CF6u);
            writer.Write((uint)orderedRefs.Length);
        }

        void Sentinel()
        {
            // MS-OSHARED 2.4.3.2, polynomial 0xAF, with the running log bytes.
            uint crc = 0;
            foreach (byte value in buffer.GetBuffer().AsSpan(log, Position() - log))
            {
                crc ^= (uint)value << 24;
                for (int bit = 0; bit < 8; bit++)
                    crc = (crc << 1) ^ ((crc & 0x80000000) != 0 ? 0xAFu : 0);
            }
            writer.Write(1u);
            writer.Write(crc);
        }
    }

    private static ExGuid Id(uint value) => new(value, new Guid((int)value, 0x12, 0x34, 1, 2, 3, 4, 5, 6, 7, 8));
    private sealed record TocFixture(byte[] Bytes, int Log, int LatestRevision, int CopyRange, int LatestProperty);
}
