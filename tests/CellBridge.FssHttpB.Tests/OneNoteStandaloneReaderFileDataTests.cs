using System.Buffers.Binary;
using System.Text;
using CellBridge.FssHttpB;

public sealed class OneNoteStandaloneReaderFileDataTests
{
    private static readonly Guid PngId = new("974CA5E8-2FD4-4216-9B9D-B2E83392757C");
    private static readonly Guid TextId = new("CF3B1825-E28C-46DD-8096-0759C458004A");
    private static readonly byte[] Png = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a0c0AAAAASUVORK5CYII=");
    private static readonly byte[] Text = Encoding.UTF8.GetBytes("Standalone test attachment.\r\n");
    private const string Name = "Attachments.one";

    [Fact]
    public void ImportsInlinePictureAndAttachmentWithTheirOwnBlobBytes()
    {
        var fixture = BuildSection();
        var graph = OneNoteStandaloneReader.Read(fixture.Bytes, Name);
        var store = OneNoteOnlineStore.Read(graph, OneNoteOnlineReadProfile.OneDrive);
        Assert.Equal(2, store.DataCells.Count);
        var page = store.DataCells.Single(cell => !cell.Equals(store.DataCell));
        CheckFile(graph, page, Id(7), 0x00080039, PngId, ".png", Png);
        CheckFile(graph, page, Id(8), 0x00080036, TextId, ".txt", Text);
        Assert.Equal(2, graph.Elements.Count(element => element.DataElementType == DataElementType.ObjectDataBLOBDataElementData));
    }

    [Theory]
    [InlineData("<file>ignored.onebin")]
    [InlineData("<invfdo>")]
    public void RejectsExternalAndInvalidFileDataReferences(string reference)
    {
        var fixture = BuildSection(reference);
        Assert.Contains("Only inline", Assert.Throws<NotSupportedException>(() =>
            OneNoteStandaloneReader.Read(fixture.Bytes, Name)).Message);
    }

    [Theory]
    [InlineData("missing", "Unresolved")]
    [InlineData("length", "file data length")]
    [InlineData("footer", "file data footer")]
    [InlineData("duplicate", "duplicate")]
    public void RejectsMalformedInlineFileStores(string fault, string reason)
    {
        string? reference = fault == "missing" ? $"<ifndf>{Guid.Empty:B}" : null;
        var fixture = BuildSection(reference, duplicate: fault == "duplicate");
        if (fault == "length")
            BinaryPrimitives.WriteUInt64LittleEndian(fixture.Bytes.AsSpan(fixture.PngOffset + 16), ulong.MaxValue);
        if (fault == "footer")
            fixture.Bytes[fixture.PngOffset + fixture.PngLength - 1] ^= 0x80;

        Assert.Contains(reason, Assert.Throws<InvalidDataException>(() =>
            OneNoteStandaloneReader.Read(fixture.Bytes, Name)).Message);
    }

    private static void CheckFile(GenericPartitionGraphSnapshot graph, CellId cell, ExGuid objectId,
        uint expectedClass, Guid fileId, string extension, byte[] contents)
    {
        var parts = graph.GetObjectPartitions(cell, objectId).OrderBy(part => part.Declaration.PartitionId).ToArray();
        Assert.Equal(new ulong[] { 1, 2, 4 }, parts.Select(part => part.Declaration.PartitionId));
        Assert.Equal(expectedClass, BinaryPrimitives.ReadUInt32LittleEndian(parts[2].Content));
        var properties = new Dictionary<uint, ReadOnlyMemory<byte>>();
        int budget = 100;
        OneNotePropertySet.Validate(parts[0], cell, cell.LongId, ref budget, properties);
        Assert.Equal(fileId, new Guid(properties[0x1C00343E].Span));
        Assert.Contains(0x0800343Du, properties.Keys);
        Assert.Equal(extension + '\0', Encoding.Unicode.GetString(properties[0x1C003424].Span));

        var blob = parts[1];
        Assert.NotNull(blob.Declaration.BlobReference);
        Assert.Contains(blob.Declaration.BlobReference!, graph.GetRequiredElements(cell));
        var reader = new BinaryReaderEx(blob.Content);
        Assert.Equal((ulong)contents.Length, Compact64bitInt.ReadValue(reader));
        Assert.Equal(contents, reader.ReadBytes(reader.Remaining));
    }

    // Independent MS-ONESTORE fixture for a section and page whose file-data
    // objects use distinct store GUIDs from their revision-store object IDs.
    private static Fixture BuildSection(string? pngReference = null, bool duplicate = false)
    {
        using var buffer = new MemoryStream();
        using var writer = new BinaryWriter(buffer, Encoding.UTF8, leaveOpen: true);
        writer.Write(new byte[1024]);
        var listCounts = new List<(int Id, int Count)>();
        var png = FileData(Png);
        var text = FileData(Text);
        var fileList = Fragment(16, 2, () =>
        {
            Node(0x094, 1, () => { Chunk(png); writer.Write(PngId.ToByteArray()); });
            Node(0x094, 1, () => { Chunk(text); writer.Write((duplicate ? PngId : TextId).ToByteArray()); });
        });

        var empty = Properties(0x80000000, [], [], 0);
        var sectionProps = Properties(0x80000001, [0x301], [], 0x20001C20);
        var seriesProps = Properties(0, [], [0xC01], 0x28001D63);
        var manifestProps = Properties(0x80000001, [0x401], [], 0x20001C1F);
        var pageProps = Properties(0x80000002, [0x901, 0xA01], [], 0x24001C20, 2);
        var imageProps = Properties(0x80000001, [0x701], [], 0x20001C3F);
        var attachmentProps = Properties(0x80000001, [0x801], [], 0x20001D9B);

        var sectionGroup = Fragment(17, 11, () =>
        {
            Node(0x0B4, 0, () => ExId(14));
            Node(0x022);
            foreach (int id in new[] { 1, 2, 3, 12 }) TableEntry(id);
            Node(0x028);
            Declare(1, 0x00060007, sectionProps, 1);
            Declare(2, 0x00020031, empty, 0);
            Declare(3, 0x00060008, seriesProps, 2);
            Node(0x0B8);
        });

        var pageGroup = Fragment(18, 18, () =>
        {
            Node(0x0B4, 0, () => ExId(15));
            Node(0x022);
            foreach (int id in new[] { 4, 5, 6, 7, 8, 9, 10 }) TableEntry(id);
            Node(0x028);
            Declare(6, 0x00060037, manifestProps, 1);
            Declare(5, 0x00020030, empty, 0);
            Declare(4, 0x0006000B, pageProps, 1);
            Declare(9, 0x00060011, imageProps, 1);
            Declare(10, 0x00060035, attachmentProps, 1);
            FileDeclaration(7, 0x00080039, pngReference ?? $"<ifndf>{PngId:B}", ".png");
            FileDeclaration(8, 0x00080036, $"<ifndf>{TextId:B}", ".txt");
            Node(0x0B8);
        });

        var section = Space(11, 16, 14, sectionGroup, 1, 2, 3);
        var page = Space(12, 17, 15, pageGroup, 6, 5, 7);
        var root = Fragment(23, 4, () =>
        {
            Node(0x008, 2, () => { Chunk(section); ExId(11); });
            Node(0x004, 0, () => ExId(11));
            Node(0x008, 2, () => { Chunk(page); ExId(12); });
            Node(0x090, 2, () => Chunk(fileList));
        });

        int log = Position();
        foreach (var (id, count) in listCounts)
        {
            writer.Write(id);
            writer.Write(count);
        }
        writer.Write(1u);
        writer.Write(IeeeCrc(buffer.GetBuffer().AsSpan(log, Position() - log - 4)));
        Nil();
        var logChunk = (log, Position() - log);
        int length = Position();

        buffer.Position = 0;
        writer.Write(new Guid("7B5C52E4-D88C-4DA7-AEB1-5378D02996D3").ToByteArray());
        writer.Write(new Guid("BF823D4F-5CAA-4CF1-9CE6-BFBAA4A74C6A").ToByteArray());
        buffer.Position = 48;
        writer.Write(new Guid("109ADD3F-911B-49F5-A5D0-1791EDC8AED8").ToByteArray());
        for (int i = 0; i < 4; i++) writer.Write(0x2Au);
        buffer.Position = 96;
        writer.Write(1u);
        buffer.Position = 160;
        Chunk(logChunk);
        Chunk(root);
        Nil();
        writer.Write((ulong)length);
        return new(buffer.ToArray(), png.Offset, png.Length);

        int Position() => (int)buffer.Position;
        void ExId(int id) { writer.Write(Id(id).Guid.ToByteArray()); writer.Write(1u); }
        void Chunk((int Offset, int Length) chunk) { writer.Write((ulong)chunk.Offset); writer.Write((uint)chunk.Length); }
        void Nil() { writer.Write(ulong.MaxValue); writer.Write(0u); }

        (int Offset, int Length) Space(int id, int revision, int groupId, (int, int) group, int content, int metadata, int objects)
        {
            int listId = id == 11 ? 19 : 21;
            var revisions = Fragment(listId, 7, () =>
            {
                Node(0x014, 0, () => { ExId(id); writer.Write(0u); });
                Node(0x01E, 0, () => { ExId(revision); writer.Write(new byte[20]); writer.Write(1u); writer.Write((ushort)0); });
                Node(0x0B0, 2, () => { Chunk(group); ExId(groupId); });
                Node(0x084, 1, () =>
                {
                    Nil();
                    writer.Write(0ul);
                    writer.Write(IeeeCrc(Enumerable.Repeat(new byte[] { 1, 0, 0, 0 }, objects).SelectMany(bytes => bytes).ToArray()));
                });
                Node(0x05A, 0, () => { ExId(content); writer.Write(1u); });
                Node(0x05A, 0, () => { ExId(metadata); writer.Write(2u); });
                Node(0x01C);
            });
            return Fragment(listId + 1, 2, () =>
            {
                Node(0x00C, 0, () => ExId(id));
                Node(0x010, 2, () => Chunk(revisions));
            });
        }

        void Node(uint id, uint baseType = 0, Action? write = null)
        {
            int offset = Position();
            writer.Write(0u);
            write?.Invoke();
            int end = Position();
            buffer.Position = offset;
            writer.Write(0x80000000u | (baseType << 27) | ((uint)(end - offset) << 10) | id);
            buffer.Position = end;
        }

        (int Offset, int Length) Fragment(int id, int count, Action write)
        {
            listCounts.Add((id, count));
            int start = Position();
            writer.Write(0xA4567AB1F5F7F4C4ul);
            writer.Write(id);
            writer.Write(0u);
            write();
            Nil();
            writer.Write(0x8BC215C38233BA4Bul);
            return (start, Position() - start);
        }

        (int Offset, int Length) FileData(byte[] data)
        {
            int offset = Position();
            writer.Write(new Guid("BDE316E7-2665-4511-A4C4-8D4D0B7A9EAC").ToByteArray());
            writer.Write((ulong)data.Length);
            writer.Write(new byte[12]);
            int padding = (8 - (52 + data.Length) % 8) % 8;
            writer.Write(data);
            writer.Write(new byte[padding]);
            writer.Write(new Guid("71FBA722-0F79-4A0B-BB13-899256426B24").ToByteArray());
            return (offset, Position() - offset);
        }

        (int Offset, int Length) Properties(uint header, uint[] oids, uint[] osids, uint property, uint? count = null)
        {
            int offset = Position();
            writer.Write(header);
            foreach (uint oid in oids) writer.Write(oid);
            if ((header & 0x80000000) == 0)
            {
                writer.Write((uint)osids.Length);
                foreach (uint osid in osids) writer.Write(osid);
            }
            writer.Write((ushort)(property == 0 ? 0 : 1));
            if (property != 0) writer.Write(property);
            if (count is uint value) writer.Write(value);
            return (offset, Position() - offset);
        }

        void TableEntry(int id) => Node(0x024, 0, () => { writer.Write(id); writer.Write(Id(id).Guid.ToByteArray()); });

        void Declare(int id, uint jcid, (int, int) location, byte flags) => Node(0x0A4, 1, () =>
        {
            Chunk(location);
            writer.Write((id << 8) | 1);
            writer.Write(jcid);
            writer.Write(flags);
            writer.Write((byte)1);
        });

        void FileDeclaration(int id, uint jcid, string reference, string extension) => Node(0x072, 0, () =>
        {
            writer.Write((id << 8) | 1);
            writer.Write(jcid);
            writer.Write((byte)1);
            WriteString(reference);
            WriteString(extension);
        });

        void WriteString(string value)
        {
            writer.Write(value.Length);
            writer.Write(Encoding.Unicode.GetBytes(value));
        }
    }

    private static uint IeeeCrc(ReadOnlySpan<byte> bytes)
    {
        uint crc = uint.MaxValue;
        foreach (byte value in bytes)
        {
            crc ^= value;
            for (int bit = 0; bit < 8; bit++)
                crc = (crc >> 1) ^ ((crc & 1) == 0 ? 0u : 0xEDB88320u);
        }
        return ~crc;
    }

    private static ExGuid Id(int id) => new(1, new Guid(id, 0x12, 0x34, 1, 2, 3, 4, 5, 6, 7, 8));
    private sealed record Fixture(byte[] Bytes, int PngOffset, int PngLength);
}
