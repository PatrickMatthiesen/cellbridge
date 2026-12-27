using System.Runtime.CompilerServices;
using System.Text;
using CellBridge.OfficeInspectors;
using CellBridge.OfficeInspectors.Parsers;

namespace CellBridge.FssHttp.Tests;

public sealed class OfficeInspectorParserTests
{
    [Fact]
    public void BitRangesIncludeSignBitsAndFullWidthsWithoutAllocating()
    {
        var reader = new BinaryItem();
        Assert.Equal(0x81, reader.GetBits((byte)0x81, 0, 8));
        Assert.Equal(0x8001, reader.GetBits((short)-32767, 0, 16));
        Assert.Equal(0x8000_0001U, reader.GetBits(int.MinValue + 1, 0, 32));
        Assert.Equal(0x8000_0000_0000_0001UL, reader.GetBits(long.MinValue + 1, 0, 64));
        Assert.Equal(0x8123_4567UL, reader.GetBits(unchecked((long)0x8123_4567_0000_0000UL), 32, 32));
        Assert.Equal(0UL, reader.GetBits(-1L, 63, 0));

        ulong total = 0;
        long before = GC.GetAllocatedBytesForCurrentThread();
        for (int i = 0; i < 1000; i++)
        {
            total += reader.GetBits((byte)0x80, 7, 1);
            total += reader.GetBits(short.MinValue, 15, 1);
            total += reader.GetBits(int.MinValue, 31, 1);
            total += reader.GetBits(long.MinValue, 63, 1);
        }
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.Equal(4000UL, total);
        Assert.Equal(0, allocated);
    }

    [Fact]
    public void BitRangesCannotWrapOrExceedTheSource()
    {
        var reader = new BinaryItem();
        Assert.Throws<ArgumentOutOfRangeException>(() => reader.GetBits((byte)0, -1, 1));
        Assert.Throws<ArgumentOutOfRangeException>(() => reader.GetBits((short)0, 6, 11));
        Assert.Throws<ArgumentOutOfRangeException>(() => reader.GetBits(0, 0, -1));
        Assert.Throws<ArgumentOutOfRangeException>(() => reader.GetBits(0L, 1, int.MaxValue));
        Assert.Throws<ArgumentOutOfRangeException>(() => reader.GetBits(0L, 64, 1));
    }

    [Fact]
    public void HeaderFieldsRetainAllDeclaredBits()
    {
        using var flags = new MemoryStream([2, 0, 6, 0, 0xc0, 0xff, 0]);
        var additional = new AdditionalFlags();
        additional.Parse(flags);
        Assert.Equal(0x3ff, additional.Reserved);

        using var stream = new MemoryStream([0x56, 0x34, 0x12, 0x80]);
        var header = new ObjectSpaceObjectStreamHeader();
        header.Parse(stream);
        Assert.Equal(0x12_3456U, header.Count);
        Assert.Equal(1, header.B);
    }

    [Theory]
    [InlineData("F0FFFFFFFF", 0x7_FFFF_FFFFUL)]
    [InlineData("E0FFFFFFFFFF", 0x3FF_FFFF_FFFFUL)]
    [InlineData("C0FFFFFFFFFFFF", 0x1_FFFF_FFFF_FFFFUL)]
    [InlineData("1000000001", 1UL << 27)]
    [InlineData("40000001000080", (1UL << 48) | (1UL << 17))]
    public void WideCompactIntegersPreserveHighBytesAndStopAtTheNextField(string hex, ulong expected)
    {
        using var stream = new MemoryStream([.. Convert.FromHexString(hex), 0x55]);
        var value = new CompactUnsigned64bitInteger().TryParse(stream);
        Assert.Equal(expected, value.GetUint(value));
        Assert.Equal(0x55, stream.ReadByte());
    }

    [Fact]
    public void CompactLookaheadUsesTheOffsetAndRestoresPositionOnFailure()
    {
        using var stream = new MemoryStream([0x55, 0x80, 1, 0, 0, 0, 1, 0, 0, 0, 0x80]);
        var probe = new LookaheadProbe();
        probe.Parse(stream);
        Assert.Equal(0x55, stream.ReadByte());
    }

    [Fact]
    public void CharacterReadsReportEofAndStopAtTheFirstCompleteCharacter()
    {
        var probe = new CharacterProbe();
        using var empty = new MemoryStream();
        using var truncated = new MemoryStream([0xe2, 0x82]);
        using var valid = new MemoryStream([0xe2, 0x82, 0xac, 0x55]);
        Assert.Throws<EndOfStreamException>(() => probe.Parse(empty));
        Assert.Throws<EndOfStreamException>(() => probe.Parse(truncated));
        probe.Parse(valid);
        Assert.Equal('€', probe.Value);
        Assert.Equal(0x55, valid.ReadByte());
    }

    [Fact]
    public void StringItemsReadExactlyTheDeclaredUtf16CodeUnits()
    {
        using var stream = new MemoryStream([0, 5, .. Encoding.Unicode.GetBytes("😀"), 0x55]);
        var item = new StringItem();
        item.Parse(stream);
        Assert.Equal("", item.Content);
        item.Parse(stream);
        Assert.Equal("😀", item.Content);
        Assert.Equal(0x55, stream.ReadByte());

        using var truncated = new MemoryStream([3, 0x41]);
        Assert.Throws<InvalidDataException>(() => item.Parse(truncated));
    }

    [Fact]
    public void ZipFileNamesCountBytesAndZip64LengthsCannotWrap()
    {
        using var file = new MemoryStream([.. new byte[26], 2, 0, 1, 0, 0xc3, 0xa9, 0x44, 0x55]);
        var local = new LocalFileHeader();
        local.Parse(file);
        Assert.Equal("é", local.FileName);
        Assert.Equal(0x44, Assert.Single(local.ExtraField));
        Assert.Equal(0x55, file.ReadByte());

        using var record = new MemoryStream([0x50, 0x4b, 6, 6, 45, 0, 0, 0, 1, 0, 0, 0,
            .. new byte[44], 0x55]);
        Assert.Throws<InvalidDataException>(() => new Zip64EndOfCentralDirectoryRecord().Parse(record));
        Assert.Equal(0x55, record.ReadByte());
    }

    [Fact]
    public void LengthsAreCheckedBeforeNarrowingOrAllocating()
    {
        // 2^32 + 1 encoded in the nine-byte compact form.
        byte[] length = [0x80, 1, 0, 0, 0, 1, 0, 0, 0];
        using var binary = new MemoryStream([.. length, 0x55]);
        using var text = new MemoryStream([.. length, 0x41, 0]);
        using var data = new MemoryStream([0xb0, 24, 0, 0, .. length, 0x55]);
        using var property = new MemoryStream([0xff, 0xff, 0xff, 0xff]);
        using var sets = new MemoryStream([0xff, 0xff, 0xff, 0xff, 0, 0, 0, 0]);
        Assert.Throws<InvalidDataException>(() => new BinaryItem().Parse(binary));
        Assert.Throws<InvalidDataException>(() => new StringItem().Parse(text));
        Assert.Throws<InvalidDataException>(() => new ObjectData().Parse(data));
        Assert.Throws<InvalidDataException>(() => new PrtFourBytesOfLengthFollowedByData().Parse(property));
        Assert.Throws<InvalidDataException>(() => new PrtArrayOfPropertyValues().Parse(sets));
        Assert.Equal(0x55, binary.ReadByte());
        Assert.Equal(0x55, data.ReadByte());
    }

    [Fact]
    public void TruncatedObjectPreamblesCannotConsumeTheFollowingRecord()
    {
        using var references = new MemoryStream([0xb0, 2, 3, 0x55]);
        Assert.Throws<InvalidDataException>(() => new ObjectData().Parse(references));
        Assert.Equal(0x55, references.ReadByte());

        using var cells = new MemoryStream([0xb0, 4, 0, 3, 0x55]);
        Assert.Throws<InvalidDataException>(() => new ObjectData().Parse(cells, 4UL));
        Assert.Equal(0x55, cells.ReadByte());

        using var size = new MemoryStream([0xb0, 4, 0, 0, 0x55]);
        Assert.Throws<EndOfStreamException>(() => new ObjectData().Parse(size));
        Assert.Equal(0x55, size.ReadByte());
    }

    [Fact]
    public void NestedObjectsStayWithinTheirDeclaredPayload()
    {
        using var stream = new MemoryStream([0xb0, 14, 0, 0, 9, 0x34, 0x12, 0x01, 0, 0x55]);
        var data = new ObjectData();
        data.Parse(stream, 4UL);
        Assert.Equal(0x1234, data.JCID.Index);
        Assert.Equal(1, data.JCID.A);
        Assert.Equal(0x55, stream.ReadByte());

        using var shortObject = new MemoryStream([0xb0, 8, 0, 0, 3, 0, 0x55]);
        Assert.Throws<EndOfStreamException>(() => new ObjectData().Parse(shortObject, 4UL));
        Assert.Equal(0x55, shortObject.ReadByte());

        // A truncated leaf header must not take its signature from the next object.
        using var leaf = new MemoryStream([0xb0, 10, 0, 0, 5, 0xfc, 0, 0x55]);
        Assert.Throws<EndOfStreamException>(() => new ObjectData().Parse(leaf));
        Assert.Equal(0x55, leaf.ReadByte());
    }

    [Fact]
    public void NestedStreamsRestoreTheParentAndReleaseBothInputs()
    {
        var probe = new NestedProbe();
        var (outer, inner) = ParseNested(probe);
        GC.Collect();
        Assert.False(outer.IsAlive);
        Assert.False(inner.IsAlive);
        Assert.Equal(0x55, probe.Last);
        GC.KeepAlive(probe);
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static (WeakReference, WeakReference) ParseNested(NestedProbe probe)
    {
        using var stream = new MemoryStream([0x33, 0x55]);
        probe.Parse(stream);
        return (new WeakReference(stream), probe.Inner);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ParsedAndPartialTreesReleaseTheOriginalInput(bool truncated)
    {
        var (result, bytes) = Inspect(truncated);
        Assert.Equal(!truncated, result.Parsed);
        Assert.Equal(result.ByteLength, result.Consumed);
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
        Assert.False(bytes.IsAlive);
        Assert.Equal((ushort)13, result.Response.ProtocolVersion);
        Assert.Equal(StreamObjectTypeHeaderStart.FsshttpbResponse, result.Response.ResponseStart.Type);
        GC.KeepAlive(result);
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static (ResponseInspection, WeakReference) Inspect(bool truncated)
    {
        byte[] response = [13, 0, 11, 0, 0x9d, 0xcf, 0x29, 0xf3, 0x39, 0x94, 6, 0x9b,
            0x16, 3, 2, 0, 0, 0x8b, 1];
        if (truncated) response = response[..^1];
        return (OfficeInspector.ParseResponse(response), new WeakReference(response));
    }

    private sealed class CharacterProbe : BaseStructure
    {
        public char Value { get; private set; }

        protected override void ParseCore(Stream s) => Value = ReadChar(Encoding.UTF8);
    }

    private sealed class LookaheadProbe : BaseStructure
    {
        protected override void ParseCore(Stream s)
        {
            Assert.Equal(0x1_0000_0001L, ReadCompactUnsigned64bitIntegerValue(1));
            Assert.Throws<EndOfStreamException>(() => ReadCompactUnsigned64bitIntegerValue(10));
        }
    }

    private sealed class NestedProbe : BaseStructure
    {
        public WeakReference Inner { get; private set; } = null!;
        public byte Last { get; private set; }

        protected override void ParseCore(Stream s)
        {
            Assert.Equal(0x33, ReadByte());
            using var nested = new MemoryStream([0x80, 0]);
            Inner = new WeakReference(nested);
            Assert.Throws<EndOfStreamException>(() => Parse(nested, true));
            Last = ReadByte();
        }

        protected override void ParseCore(Stream s, bool is2ndParse) => ReadINT64();
    }
}
