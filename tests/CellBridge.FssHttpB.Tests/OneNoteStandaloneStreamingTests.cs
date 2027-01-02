using System.Buffers.Binary;
using System.Security.Cryptography;
using CellBridge.FssHttpB;
using static CellBridge.Tests.GraphFixture;
using static CellBridge.Tests.OneNoteEditFixture;

public sealed class OneNoteStandaloneStreamingTests
{
    private static readonly Guid Seed = new("D3B4D868-75E1-4D42-92C1-44A65108D513");
    private static readonly Guid AttachmentId = new("E9F56FD0-B0D9-41D3-8BD4-4632324DBC99");
    private static readonly byte[] FileDataHeader = new Guid("BDE316E7-2665-4511-A4C4-8D4D0B7A9EAC").ToByteArray();
    private static readonly byte[] FileDataFooter = new Guid("71FBA722-0F79-4A0B-BB13-899256426B24").ToByteArray();
    private const int FileDataHeaderSize = 36;
    private const int LargeAttachmentSize = 2 * 1024 * 1024;

    [Fact]
    public async Task StreamsSectionWithMultiplePagesAndSharedAttachments()
    {
        var random = new Random(284);
        var large = new byte[LargeAttachmentSize];
        var small = new byte[4096 + 4]; // This payload ends at the footer without padding.
        random.NextBytes(large);
        random.NextBytes(small);
        var store = CreateSection((AttachmentId, large), (AttachmentId, large), (Guid.NewGuid(), small));
        Assert.Equal(4, store.DataCells.Count);
        byte[] expected = OneNoteStandaloneWriter.Write(store, Seed);
        var document = OneNoteStandaloneWriter.Build(store, Seed);
        await CheckFullAndChunkedAsync(expected, document);

        int firstHeader = expected.AsSpan().IndexOf(FileDataHeader);
        Assert.InRange(firstHeader, 1024, expected.Length - large.Length - FileDataHeaderSize);
        int largeStart = firstHeader + FileDataHeaderSize;
        int largeEnd = largeStart + large.Length;
        int secondHeader = expected.AsSpan(largeEnd).IndexOf(FileDataHeader);
        Assert.True(secondHeader >= 0);
        int smallStart = largeEnd + secondHeader + FileDataHeaderSize;
        int smallEnd = smallStart + small.Length;
        Assert.Equal(-1, expected.AsSpan(smallEnd).IndexOf(FileDataHeader));
        Assert.Equal((ulong)large.Length, BinaryPrimitives.ReadUInt64LittleEndian(expected.AsSpan(firstHeader + 16)));
        Assert.True(expected.AsSpan(largeStart, large.Length).SequenceEqual(large));
        Assert.True(expected.AsSpan(smallStart, small.Length).SequenceEqual(small));
        Assert.True(expected.AsSpan(smallEnd).StartsWith(FileDataFooter));

        foreach (int offset in new[]
        {
            0, 1023, 1024, 1025, largeStart - 1, largeStart, largeStart + 123,
            largeEnd - 1, largeEnd, smallEnd - 1, smallEnd, expected.Length - 1,
        })
            await CheckRangeAsync(document, expected, offset, 1);

        await CheckRangeAsync(document, expected, 1023, 2);
        await CheckRangeAsync(document, expected, largeStart - 1, 2);
        await CheckRangeAsync(document, expected, largeEnd - 1, 2);
        await CheckRangeAsync(document, expected, smallEnd - 1, 2);
        await CheckRangeAsync(document, expected, largeEnd - 3, smallStart - largeEnd + 6);
    }

    [Fact]
    public void BuildRejectsDifferentPayloadsForTheSameFileDataGuid()
    {
        var store = CreateSection((AttachmentId, [1, 2, 3]), (AttachmentId, [1, 2, 4]));
        var error = Assert.Throws<InvalidDataException>(() => OneNoteStandaloneWriter.Build(store, Seed));
        Assert.Contains("conflicting payloads", error.Message);
    }

    [Fact]
    public async Task DeferredAttachmentsReadOnlyProbesAndSelectedRange()
    {
        var attachment = new byte[LargeAttachmentSize];
        new Random(284).NextBytes(attachment);
        var inline = CreateSection((AttachmentId, attachment), (AttachmentId, attachment));
        using var source = DeferBlobs(inline, out var store);
        byte[] expected = OneNoteStandaloneWriter.Write(inline, Seed);
        await Assert.ThrowsAsync<InvalidOperationException>(async () =>
            await OneNoteStandaloneWriter.BuildAsync(store, null, Seed));

        var document = await OneNoteStandaloneWriter.BuildAsync(store, source, Seed);
        Assert.Equal(64, source.BytesRead);

        int payloadStart = expected.AsSpan().IndexOf(FileDataHeader) + FileDataHeaderSize;
        await CheckRangeAsync(document, expected, payloadStart + 12345, 64);
        Assert.Equal(64 + 64, source.BytesRead);

        await CheckFullAndChunkedAsync(expected, document);
        Assert.Equal(expected, document.ToArray());
    }

    [Theory]
    [InlineData(true, false, false)]
    [InlineData(false, false, false)]
    [InlineData(true, true, false)]
    [InlineData(false, true, false)]
    [InlineData(false, false, true)]
    public async Task DeferredDuplicatesCompareFileBytesAcrossDifferentEnvelopes(bool keepFirstInline, bool differentBytes,
        bool differentLength)
    {
        var first = new byte[128 * 1024];
        new Random(284).NextBytes(first);
        var second = first[..(first.Length - (differentLength ? 1 : 0))];
        if (differentBytes) second[^1] ^= 0xFF;
        var inline = CreateSection((AttachmentId, first), (AttachmentId, second));
        using var source = DeferBlobs(inline, out var store, keepFirstInline, expandSecondLength: !keepFirstInline);

        if (differentBytes || differentLength)
        {
            var error = await Assert.ThrowsAsync<InvalidDataException>(async () =>
                await OneNoteStandaloneWriter.BuildAsync(store, source, Seed));
            Assert.Equal("OneNote file data GUID identifies conflicting payloads.", error.Message);
        }
        else
        {
            var document = await OneNoteStandaloneWriter.BuildAsync(store, source, Seed);
            Assert.Equal(OneNoteStandaloneWriter.Write(inline, Seed), document.ToArray());
        }

        if (differentLength) Assert.Equal(64, source.BytesRead);
        Assert.InRange(source.LargestRead, 32, 64 * 1024);
    }

    [Fact]
    public async Task StreamsTableOfContentsAcrossHeaderAndMetadataRanges()
    {
        var entries = Enumerable.Range(1, 180).Select(i => new OneNoteOnlineSectionEntry($"Section {i}.one",
            new Guid(i, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0))).ToArray();
        var store = OneNoteOnlineStore.Read(OneNoteOnlineFactory.CreateTableOfContents("Index.onetoc2", entries));
        byte[] expected = OneNoteStandaloneWriter.Write(store, Seed);
        var document = OneNoteStandaloneWriter.Build(store, Seed);
        await CheckFullAndChunkedAsync(expected, document);
        await CheckRangeAsync(document, expected, 0, 1);
        await CheckRangeAsync(document, expected, 1023, 2);
        await CheckRangeAsync(document, expected, 1024, 1);
        await CheckRangeAsync(document, expected, expected.Length - 1, 1);
        Assert.Equal(document.Length, OneNoteStandaloneWriter.Build(store).Length);
    }

    [Fact]
    public async Task ValidatesRangeBoundsAndCancellation()
    {
        var store = OneNoteOnlineStore.Read(OneNoteOnlineFactory.CreateSection("Notes.one"));
        var document = OneNoteStandaloneWriter.Build(store);
        using var output = new MemoryStream();
        await document.WriteRangeAsync(0, 0, output);
        await document.WriteRangeAsync(document.Length, 0, output);

        foreach (var (offset, length) in new (long, long)[]
        {
            (-1, 0), (0, -1), (document.Length + 1, 0), (document.Length, 1), (1, long.MaxValue),
        })
            await Assert.ThrowsAsync<ArgumentOutOfRangeException>(() => document.WriteRangeAsync(offset, length, output).AsTask());

        await Assert.ThrowsAsync<ArgumentNullException>(() => document.WriteRangeAsync(0, 1, null!).AsTask());
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => document.WriteRangeAsync(0, 1, output, new(true)).AsTask());
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public async Task BuildingAndStreamingAShortRangeDoesNotAllocateAnAttachmentSizedBuffer()
    {
        var payload = new byte[LargeAttachmentSize];
        Array.Fill(payload, (byte)0xD5);
        var store = CreateSection((AttachmentId, payload));
        var buffer = new byte[64];
        using var output = new MemoryStream(buffer, writable: true);
        var warmup = OneNoteStandaloneWriter.Build(store, Seed);
        await warmup.WriteRangeAsync(warmup.Length / 2, buffer.Length, output);
        output.Position = 0;
        Array.Clear(buffer);

        long start = GC.GetAllocatedBytesForCurrentThread();
        var document = OneNoteStandaloneWriter.Build(store, Seed);
        var write = document.WriteRangeAsync(document.Length / 2, buffer.Length, output);
        long allocated = GC.GetAllocatedBytesForCurrentThread() - start;

        Assert.True(write.IsCompletedSuccessfully);
        await write;
        Assert.Equal(buffer.Length, output.Position);
        Assert.All(buffer, value => Assert.Equal((byte)0xD5, value));
        Assert.InRange(allocated, 0, 256 * 1024);
    }

    private static async Task CheckFullAndChunkedAsync(byte[] expected, OneNoteStandaloneDocument document)
    {
        Assert.Equal(expected.LongLength, document.Length);
        using var output = new MemoryStream(expected.Length);
        await document.WriteRangeAsync(0, document.Length, output);
        Assert.Equal(document.Length, output.Length);
        Assert.True(output.GetBuffer().AsSpan(0, expected.Length).SequenceEqual(expected));
        output.SetLength(0);

        const int chunkSize = 4093;
        for (long offset = 0; offset < document.Length; offset += chunkSize)
            await document.WriteRangeAsync(offset, Math.Min(chunkSize, document.Length - offset), output);
        Assert.Equal(document.Length, output.Length);
        Assert.True(output.GetBuffer().AsSpan(0, expected.Length).SequenceEqual(expected));
    }

    private static async Task CheckRangeAsync(OneNoteStandaloneDocument document, byte[] expected, int offset, int length)
    {
        using var output = new MemoryStream(length);
        await document.WriteRangeAsync(offset, length, output);
        Assert.Equal(expected[offset..(offset + length)], output.ToArray());
    }

    private static TrackingStream DeferBlobs(OneNoteOnlineStore inline, out OneNoteOnlineStore store,
        bool keepFirstInline = false, bool expandSecondLength = false)
    {
        using var wire = new MemoryStream();
        var deferred = new Dictionary<ExGuid, GenericPartitionGraphSnapshot.DeferredBlobInfo>();
        var elements = new List<DataElement>();
        int blobNumber = 0;
        foreach (var element in inline.Graph.Elements)
        {
            if (element.DataElementType != DataElementType.ObjectDataBLOBDataElementData ||
                (++blobNumber == 1 && keepFirstInline))
            {
                elements.Add(element);
                continue;
            }

            var envelope = element.Data!;
            if (blobNumber == 2 && expandSecondLength)
            {
                var body = IndexedGraphRecords.ReadBlobView(element);
                // Use a wider, valid Binary Item compact length in the second BLOB.
                Assert.True(Compact64bitInt.TryDecode(body.Span, out ulong length, out int prefix));
                var alternate = new BinaryWriterEx();
                StreamObjectHeaderStart.WriteStart32Bit(alternate, StreamObjectTypeHeaderStart.ObjectDataBLOB,
                    checked(body.Length - prefix + 9));
                alternate.WriteByte(0x80);
                alternate.WriteUInt64(length);
                alternate.WriteBytes(body.Span[prefix..]);
                envelope = alternate.MoveToArray();
            }

            var id = element.DataElementExtendedGuid;
            deferred.Add(id, new(id, element.SerialNumber, wire.Position, envelope.Length, SHA256.HashData(envelope)));
            wire.Write(envelope);
        }
        var graph = GenericPartitionGraphSnapshot.CreateOnlineOwned(elements, inline.Graph.StorageIndex, deferredBlobs: deferred);
        store = OneNoteOnlineStore.Read(graph);
        return new(wire.ToArray());
    }

    private sealed class TrackingStream(byte[] bytes) : MemoryStream(bytes, writable: false)
    {
        public long BytesRead { get; private set; }
        public int LargestRead { get; private set; }

        public override int Read(Span<byte> buffer)
        {
            int count = base.Read(buffer);
            BytesRead += count;
            return count;
        }

        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            LargestRead = Math.Max(LargestRead, buffer.Length);
            return ValueTask.FromResult(Read(buffer.Span));
        }
    }

    private static OneNoteOnlineStore CreateSection(params (Guid Id, byte[] Payload)[] attachments)
    {
        var graph = OneNoteOnlineFactory.CreateSection("Attachments.one");
        var store = OneNoteOnlineStore.Read(graph);
        var elements = graph.Elements.ToList();
        var mappings = ReadMappings(graph).ToList();
        var pages = attachments.Select(_ => new CellId(store.DataCell.LongId, NewId())).ToArray();
        var series = NewId();
        var sectionGroup = Group(NewId(),
            new(store.ContentRoot, 1, Properties([series], [], (0x24001C20, U32(1))), [series]),
            Jcid(series, 0x00060008),
            new(series, 1, Properties([], pages, (0x2C001D63, U32((uint)pages.Length))), Cells: pages));
        AddRevision(store.DataCell, graph.GetCurrentRevision(store.DataCell), sectionGroup);

        for (int i = 0; i < attachments.Length; i++)
        {
            var (fileId, payload) = attachments[i];
            var blob = NewId();
            var wire = new BinaryWriterEx();
            new BinaryItem(payload).Serialize(wire);
            elements.Add(StorageManifestBuilder.BuildObjectDataBlobDataElement(blob, SerialNumber.Null, wire.MoveToArray()));

            var manifest = NewId();
            var metadata = NewId();
            var page = NewId();
            var owner = NewId();
            var file = NewId();
            var group = Group(NewId(),
                Jcid(manifest, 0x00060037),
                new(manifest, 1, Properties([page], [], (0x24001C1F, U32(1))), [page]),
                Jcid(metadata, 0x00020030),
                new(metadata, 1, Properties([], [], (0x1C001CF3, Atom($"Page {i + 1}")))),
                Jcid(page, 0x0006000B),
                new(page, 1, Properties([owner], [], (0x24001C20, U32(1))), [owner]),
                Jcid(owner, 0x00060035),
                new(owner, 1, Properties([file], [], (0x20001D9B, []), (0x1C001D9C, Atom("payload.bin"))), [file]),
                Jcid(file, 0x00080036),
                new(file, 1, Properties([], [], (0x1C00343E, [.. U32(16), .. fileId.ToByteArray()]),
                    (0x0800343D, []), (0x1C003424, Atom(".bin")))),
                new(file, 2, [], Blob: blob));
            AddRevision(pages[i], ExGuid.Null, group, (1, manifest), (2, metadata));
        }

        elements.Single(element => element.DataElementExtendedGuid.Equals(graph.StorageIndex)).Data =
            StorageIndexPatch.Serialize(mappings);
        return OneNoteOnlineStore.Read(GenericPartitionGraphSnapshot.Create(elements, graph.StorageIndex));

        static Item Jcid(ExGuid id, uint value) => new(id, 4, U32(value));

        void AddRevision(CellId cell, ExGuid parent, DataElement group, params (uint Role, ExGuid Object)[] roots)
        {
            var revision = NewId();
            var manifest = Revision(NewId(), revision, parent, group.DataElementExtendedGuid, roots);
            var head = Cell(NewId(), revision);
            var previous = mappings.FindIndex(mapping => cell.Equals(mapping.Cell));
            if (previous >= 0)
            {
                elements.RemoveAll(element => element.DataElementExtendedGuid.Equals(mappings[previous].Target));
                mappings.RemoveAt(previous);
            }
            mappings.Add(CellMapping(cell, head));
            mappings.Add(RevisionMapping(revision, manifest));
            elements.AddRange([group, manifest, head]);
        }
    }
}
