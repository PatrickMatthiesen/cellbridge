using System.Buffers;
using System.IO.Compression;
using System.IO.Hashing;
using System.Text;
using CellBridge.AspNetCore;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.FssHttp.Tests;

public sealed class OcsRevisionMetadataTests
{
    private const string Index = OcsRevisionMetadata.IndexPath;
    private const string RevisionStream = "alt/xl/revisionEx/revStream1.xml";
    private const string RevisionNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
    private const string SpreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string IndexXml = $"""
        <revHdrs xmlns="{RevisionNamespace}" maxRev="42" savedRev="7" future="ignored">
          <future arbitrary="ignored"/>
        </revHdrs>
        """;
    private const string StreamXml = $"<revStream xmlns=\"{RevisionNamespace}\"><xrr rev=\"42\"/></revStream>";

    [Theory]
    [InlineData(0)]
    [InlineData(8)]
    public void Reads_only_the_index_at_the_exact_path(ushort method)
    {
        using var blob = Member(IndexXml, method, out var attributes);

        Assert.Equal(new OcsRevisionMetadata(42, 7), Validate(Index, attributes, blob));
        Assert.Null(Validate("alt/xl/revisionEx/revindex.xml", attributes, blob));
        Assert.Null(Validate("alt/vendor/part.data", attributes, blob));
    }

    [Theory]
    [InlineData(Index, IndexXml, 7L)]
    [InlineData(RevisionStream, StreamXml, null)]
    public void Reads_the_compressed_member_once(string key, string xml, long? saved)
    {
        using var blob = Member(xml, 8, out var attributes);
        var blocks = Assert.IsAssignableFrom<IList<ReadOnlyMemory<byte>>>(blob.Blocks);
        var block = Assert.Single(blocks);
        using var observed = new ObservedMemory(block.ToArray());
        blocks[0] = observed.Memory;
        try
        {
            Assert.Equal(new OcsRevisionMetadata(42, saved), Validate(key, attributes, blob));
            Assert.Equal(1, observed.Reads);
        }
        finally
        {
            blocks[0] = block;
        }
    }

    [Theory]
    [InlineData(0)]
    [InlineData(8)]
    public void Reads_only_direct_revision_elements_in_the_revision_namespace(ushort method)
    {
        string xml = $"""
            <revStream xmlns="{RevisionNamespace}" xmlns:ext="urn:extension">
              <xrr rev="42"/>
              <future><xrr/><xrr rev="999"/></future>
              <ext:xrr rev="888"/>
              <xrr rev="3"/>
            </revStream>
            """;
        using var blob = Member(xml, method, out var attributes);

        Assert.Equal(new OcsRevisionMetadata(42, null), Validate(RevisionStream, attributes, blob));
    }

    [Theory]
    [InlineData("<revStream xmlns=\"urn:unknown\"/>")]
    [InlineData($"<revStream xmlns=\"{RevisionNamespace}\"><future><xrr rev=\"42\"/></future></revStream>")]
    [InlineData($"<revStream xmlns=\"{RevisionNamespace}\"><xrr rev=\"42\"/><xrr/></revStream>")]
    [InlineData($"<revStream xmlns=\"{RevisionNamespace}\"><xrr rev=\"0\"/></revStream>")]
    [InlineData($"<revStream xmlns=\"{RevisionNamespace}\"><xrr rev=\"-1\"/></revStream>")]
    [InlineData($"<revStream xmlns=\"{RevisionNamespace}\"><xrr rev=\"9223372036854775808\"/></revStream>")]
    [InlineData($"<revStream xmlns=\"{RevisionNamespace}\"><xrr rev=\"42\"/><future></revStream>")]
    [InlineData("<!DOCTYPE revStream SYSTEM \"file:///unused\">" + StreamXml)]
    public void Rejects_missing_or_malformed_required_stream_metadata(string xml)
    {
        using var blob = Member(xml, 8, out var attributes);

        Assert.Throws<OcsUnsupportedException>(() => Validate(RevisionStream, attributes, blob));
    }

    [Theory]
    [InlineData("binary data")]
    [InlineData("<revHdrs")]
    [InlineData("<?xml version=\"1.0\" encoding=\"unknown\"?>" + IndexXml)]
    [InlineData("<revHdrs xmlns=\"urn:unknown\" maxRev=\"42\" savedRev=\"7\"/>")]
    [InlineData($"<revHdrs xmlns=\"{RevisionNamespace}\" maxRev=\"42\"/>")]
    [InlineData($"<revHdrs xmlns=\"{RevisionNamespace}\" maxRev=\"42\" savedRev=\"-1\"/>")]
    [InlineData($"<revHdrs xmlns=\"{RevisionNamespace}\" maxRev=\"42\" savedRev=\"43\"/>")]
    [InlineData($"<revHdrs xmlns=\"{RevisionNamespace}\" maxRev=\"9223372036854775808\" savedRev=\"7\"/>")]
    [InlineData($"<revHdrs xmlns=\"{RevisionNamespace}\" maxRev=\"42\" savedRev=\"7\"><extension></revHdrs>")]
    [InlineData("<!DOCTYPE revHdrs SYSTEM \"file:///unused\">" + IndexXml)]
    public void Invalid_or_unknown_index_metadata_is_optional(string xml)
    {
        using var blob = Member(xml, 8, out var attributes);

        Assert.Null(Validate(Index, attributes, blob));
    }

    [Fact]
    public void Validates_large_members_without_requiring_optional_index_metadata()
    {
        var binary = new byte[2 * 1024 * 1024];
        new Random(0).NextBytes(binary);
        using var opaque = Member(binary, 8, out var opaqueAttributes);
        Assert.Null(Validate("alt/vendor/data.bin", opaqueAttributes, opaque));

        string xml = IndexXml + "<!--" + new string('a', 2 * 1024 * 1024) + "-->";
        using var index = Member(xml, 8, out var indexAttributes);
        Assert.Null(Validate(Index, indexAttributes, index));
        Assert.Throws<InvalidDataException>(() => Validate(Index, indexAttributes with { Crc32 = ~indexAttributes.Crc32 }, index));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(8)]
    public void Validates_empty_members(ushort method)
    {
        using var blob = Member([], method, out var attributes);

        Assert.Null(Validate("alt/xl/workbook.xml", attributes, blob));
    }

    [Theory]
    [InlineData("crc")]
    [InlineData("method")]
    [InlineData("compressed length")]
    [InlineData("stored length")]
    [InlineData("short declared output")]
    [InlineData("long declared output")]
    [InlineData("truncated deflate")]
    [InlineData("missing empty deflate block")]
    [InlineData("invalid deflate")]
    [InlineData("trailing bytes")]
    [InlineData("trailing zero")]
    public void Rejects_corrupt_zip_even_when_metadata_is_unreadable(string defect)
    {
        byte[] content = "<revHdrs"u8.ToArray();
        byte[] packed = Deflate(content);
        var attributes = new OcsZipAttributes(8, Crc32.HashToUInt32(content), (uint)content.Length, (uint)packed.Length);
        (packed, attributes) = defect switch
        {
            "crc" => (packed, attributes with { Crc32 = ~attributes.Crc32 }),
            "method" => (packed, attributes with { Method = 9 }),
            "compressed length" => (packed, attributes with { CompressedBytes = (uint)packed.Length + 1 }),
            "stored length" => (packed, attributes with { Method = 0, UncompressedBytes = (uint)packed.Length + 1 }),
            "short declared output" => (packed, attributes with { UncompressedBytes = (uint)content.Length - 1 }),
            "long declared output" => (packed, attributes with { UncompressedBytes = (uint)content.Length + 1 }),
            "truncated deflate" => (packed[..^1], attributes with { CompressedBytes = (uint)packed.Length - 1 }),
            "missing empty deflate block" => ([], new(8, 0, 0, 0)),
            "invalid deflate" => ([0x07], attributes with { CompressedBytes = 1 }),
            "trailing bytes" => ([.. packed, 1], attributes with { CompressedBytes = (uint)packed.Length + 1 }),
            "trailing zero" => ([.. packed, 0], attributes with { CompressedBytes = (uint)packed.Length + 1 }),
            _ => throw new ArgumentOutOfRangeException(nameof(defect))
        };
        using var blob = Blob(packed);

        Assert.Throws<InvalidDataException>(() => Validate(Index, attributes, blob));
        Assert.Throws<InvalidDataException>(() => Validate(RevisionStream, attributes, blob));
    }

    [Theory]
    [InlineData("<unrecognized/>")]
    [InlineData("<!DOCTYPE unrecognized>")]
    public void Validates_remaining_payload_after_xml_stops_early(string prefix)
    {
        string xml = prefix + "<!--" + new string('a', 64 * 1024) + "-->";
        using var blob = Member(xml, 8, out var attributes);

        Assert.Null(Validate(Index, attributes, blob));
        Assert.Throws<OcsUnsupportedException>(() => Validate(RevisionStream, attributes, blob));
        foreach (var key in new[] { Index, RevisionStream })
        {
            Assert.Throws<InvalidDataException>(() => Validate(key, attributes with { Crc32 = ~attributes.Crc32 }, blob));
            Assert.Throws<InvalidDataException>(() => Validate(key, attributes with { UncompressedBytes = 32 * 1024 }, blob));
        }
    }

    [Fact]
    public void Opaque_validation_and_pointer_reads_honor_cancellation()
    {
        using var blob = Member(IndexXml, 8, out var attributes);
        var cancellation = new CancellationToken(canceled: true);

        Assert.Throws<OperationCanceledException>(() =>
            OcsRevisionMetadata.ValidateAlternate("alt/data", attributes, blob, cancellation));
        Assert.Throws<OperationCanceledException>(() =>
            OcsRevisionMetadata.ReadSavedRevision(attributes, blob, cancellation));
    }

    [Theory]
    [InlineData(0, 0)]
    [InlineData(8, 7)]
    public void Reads_workbook_pointer_from_a_bounded_prefix(ushort method, long saved)
    {
        string xml = $"""
            <workbook xmlns="{SpreadsheetNamespace}" xmlns:xr="{RevisionNamespace}">
              <future><xr:revisionPtr revIDLastSave="999"/></future>
              <xr:revisionPtr revIDLastSave="{saved}" future="ignored"/>
              <!--{new string('a', 2 * 1024 * 1024)}-->
            </workbook>
            """;
        using var blob = Member(xml, method, out var attributes);

        Assert.Equal(saved, OcsRevisionMetadata.ReadSavedRevision(attributes, blob, CancellationToken.None));
    }

    [Theory]
    [InlineData("binary data")]
    [InlineData("<workbook")]
    [InlineData($"<workbook xmlns=\"{SpreadsheetNamespace}\"/>")]
    [InlineData($"<workbook xmlns:xr=\"{RevisionNamespace}\"><xr:revisionPtr revIDLastSave=\"7\"/></workbook>")]
    [InlineData($"<workbook xmlns=\"{SpreadsheetNamespace}\"><revisionPtr revIDLastSave=\"7\"/></workbook>")]
    [InlineData($"<workbook xmlns=\"{SpreadsheetNamespace}\"><revisionPtr xmlns=\"{RevisionNamespace}\"/></workbook>")]
    [InlineData($"<workbook xmlns=\"{SpreadsheetNamespace}\"><revisionPtr xmlns=\"{RevisionNamespace}\" revIDLastSave=\"-1\"/></workbook>")]
    [InlineData($"<!DOCTYPE workbook SYSTEM \"file:///unused\"><workbook xmlns=\"{SpreadsheetNamespace}\"><revisionPtr xmlns=\"{RevisionNamespace}\" revIDLastSave=\"7\"/></workbook>")]
    public void Missing_or_unreadable_workbook_pointer_is_optional(string xml)
    {
        using var blob = Member(xml, 8, out var attributes);

        Assert.Null(OcsRevisionMetadata.ReadSavedRevision(attributes, blob, CancellationToken.None));
    }

    private static OcsRevisionMetadata? Validate(string key, OcsZipAttributes attributes, OcsBlob blob) =>
        OcsRevisionMetadata.ValidateAlternate(key, attributes, blob, CancellationToken.None);

    private static OcsBlob Member(string text, ushort method, out OcsZipAttributes attributes) =>
        Member(Encoding.UTF8.GetBytes(text), method, out attributes);

    private static OcsBlob Member(byte[] bytes, ushort method, out OcsZipAttributes attributes)
    {
        byte[] packed = method == 0 ? bytes : Deflate(bytes);
        attributes = new(method, Crc32.HashToUInt32(bytes), (uint)bytes.Length, (uint)packed.Length);
        return Blob(packed);
    }

    private static OcsBlob Blob(byte[] bytes)
    {
        var blob = new OcsBlob("test", bytes.Length, new OcsBlobBudget());
        blob.Append(bytes);
        return blob;
    }

    private static byte[] Deflate(byte[] bytes)
    {
        if (bytes.Length == 0) return [0x03, 0x00];

        using var output = new MemoryStream();
        using (var deflate = new DeflateStream(output, CompressionLevel.Fastest, leaveOpen: true))
            deflate.Write(bytes);
        return output.ToArray();
    }

    // OcsBlob reads each page through its memory manager, so a small deflated member exposes any second pass.
    private sealed class ObservedMemory(byte[] bytes) : MemoryManager<byte>
    {
        public int Reads { get; private set; }
        public override Memory<byte> Memory => CreateMemory(bytes.Length);

        public override Span<byte> GetSpan()
        {
            Reads++;
            return bytes;
        }

        public override MemoryHandle Pin(int elementIndex = 0) => throw new NotSupportedException();
        public override void Unpin() => throw new NotSupportedException();
        protected override void Dispose(bool disposing) { }
    }
}
