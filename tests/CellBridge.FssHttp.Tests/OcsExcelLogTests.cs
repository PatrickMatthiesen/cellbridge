using System.IO.Compression;
using System.IO.Hashing;
using System.Text;
using CellBridge.AspNetCore;
using CellBridge.Client.Excel;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.FssHttp.Tests;

public sealed class OcsExcelLogTests
{
    private const string Types = "alt/[Content_Types].xml";
    private const string RootRels = "alt/_rels/.rels";
    private const string Workbook = "alt/xl/workbook.xml";
    private const string WorkbookRels = "alt/xl/_rels/workbook.xml.rels";
    private const string Index = "alt/xl/revisionEx/revIndex.xml";
    private const string IndexRels = "alt/xl/revisionEx/_rels/revIndex.xml.rels";
    private const string Stream1 = "alt/xl/revisionEx/revStream1.xml";
    private const string Stream2 = "alt/xl/revisionEx/revStream2.xml";
    private const string Uid1 = "{11111111-1111-1111-1111-111111111111}";
    private const string Uid2 = "{22222222-2222-2222-2222-222222222222}";
    private const string Uid3 = "{33333333-3333-3333-3333-333333333333}";
    private const string Sheet = "{44444444-4444-4444-4444-444444444444}";
    private const string EmptySheet = "{00000000-0000-0000-0000-000000000000}";
    private const string OfficeRels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string RevisionRels = "http://schemas.microsoft.com/office/2014/relationships";
    private const string RevisionNs = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
    private const string SheetNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string InlineEdit = """<c r="B2"><c t="inlineStr"><is><x:t xml:space="preserve">  a&amp;b_x000D_  </x:t></is></c></c><l ur="vba"/>""";

    [Theory]
    [InlineData(0, 0)]
    [InlineData(8, 1)]
    public void Reads_native_cell_change_and_saved_pointer(ushort method, long saved)
    {
        var log = Read(Parts(method, saved));

        Assert.Equal("test-document", log.DocumentId);
        Assert.Equal(saved, log.SavedRevision);
        Assert.Equal(1, log.LastRevision);
        var edit = Assert.Single(log.Edits);
        Assert.Equal(1, edit.Revision);
        Assert.Equal(Guid.Parse(Uid1), edit.RevisionId);
        Assert.Equal(Guid.Empty, edit.SheetUid);
        Assert.Equal(new ExcelCellEdit("B2", ExcelCellValue.String("  a&b\r  ")), edit.Edit);
    }

    [Fact]
    public void Reopened_log_names_the_saved_host_revision_and_preserves_a_pending_suffix()
    {
        const string load = """<trm reason="Load" reasonEx="Merge - MissingRevLog" size="0" sizeLimit="0" age="0"/>""";
        string marker = Record(4, Uid1, EmptySheet, load).Replace(" author=\"Example\"", "");
        var parts = Parts();
        parts[Index] = Part(IndexXml(4, 6, 4, Header(1, 4, 6, Uid1, Uid3)));
        parts[Stream1] = Part(StreamXml(marker + Record(5, Uid2, Sheet, InlineEdit) +
            Record(6, Uid3, Sheet, """<c r="A1"><c/></c>""")));
        var live = Read(parts);
        Assert.Equal([5L, 6L], live.Edits.Select(edit => edit.Revision));
        var host = Pointer(4, Uid1);
        Assert.True(live.StartsAt(host));
        Assert.False(live.StartsAt(null));
        Assert.False(live.StartsAt(Pointer(4, Uid2)));
        Assert.False(live.StartsAt(Pointer(3, Uid1)));
        Assert.False(live.StartsAt(host with { DocumentId = "other" }));
        Assert.False(live.SavedIn(host));

        parts[Index] = Part(IndexXml(4, 6, 5, Header(1, 4, 6, Uid1, Uid3)));
        var checkpoint = Read(parts);
        Assert.True(checkpoint.Extends(live));
        Assert.True(checkpoint.SavedIn(Pointer(5, Uid2)));
        Assert.False(checkpoint.SavedIn(Pointer(6, Uid3)));
        Assert.False(live.Extends(checkpoint));
        parts[Stream1] = Part(StreamXml(marker + Record(5, Uid2, Sheet, InlineEdit.Replace("B2", "C3")) +
            Record(6, Uid3, Sheet, """<c r="A1"><c/></c>""")));
        Assert.False(Read(parts).Extends(live));
        parts[Stream1] = Part(StreamXml(marker.Replace("Load", "Other") + Record(5, Uid2, Sheet, InlineEdit) +
            Record(6, Uid3, Sheet, """<c r="A1"><c/></c>""")));
        Assert.Throws<InvalidDataException>(() => Read(parts));

        static OcsWorkbookRevision Pointer(long saved, string id) => OcsExcelLog.ReadWorkbookRevision(Part($"""
            <workbook xmlns="{SheetNs}" xmlns:xr="{RevisionNs}" xmlns:xr10="http://schemas.microsoft.com/office/spreadsheetml/2016/revision10">
              <xr:revisionPtr revIDLastSave="{saved}" documentId="test-document" xr10:uidLastSave="{id}"/>
            </workbook>
            """), CancellationToken.None)!;
    }

    [Fact]
    public void Reads_contiguous_retained_records_across_streams()
    {
        var parts = Parts(bothStreams: true);
        parts[Index] = Part(IndexXml(3, 5, 3, Header(1, 3, 4, Uid1, Uid2) + Header(2, 5, 5, Uid3, Uid3)));
        parts[Stream1] = Part(StreamXml(
            Record(3, Uid1, Sheet, """<c r="A1"><c><v>42.5</v></c></c>""") +
            Record(4, Uid2, Sheet, """<c r="A1"><c t="b"><v>1</v></c></c>""")));
        parts[Stream2] = Part(StreamXml(Record(5, Uid3, Sheet, """<c r="A1"><c/></c>""")));

        var log = Read(parts);

        Assert.Equal(3, log.SavedRevision);
        Assert.Equal(5, log.LastRevision);
        Assert.Equal([3L, 4L, 5L], log.Edits.Select(edit => edit.Revision));
        Assert.All(log.Edits, edit => Assert.Equal(Guid.Parse(Sheet), edit.SheetUid));
        Assert.Equal([ExcelCellValue.Number(42.5), ExcelCellValue.Boolean(true), ExcelCellValue.Blank],
            log.Edits.Select(edit => edit.Edit.Value));
    }

    [Fact]
    public void Retains_a_later_reversal_as_its_own_edit()
    {
        var parts = Parts(bothStreams: true);
        parts[Index] = Part(IndexXml(1, 3, 1, Header(1, 1, 1, Uid1, Uid1) + Header(2, 2, 3, Uid2, Uid3)));
        parts[Stream1] = Part(StreamXml(Record(1, Uid1, Sheet, Change("before"))));
        parts[Stream2] = Part(StreamXml(Record(2, Uid2, Sheet, Change("after")) +
            Record(3, Uid3, Sheet, Change("before"))));

        var log = Read(parts);

        Assert.Equal(1, log.SavedRevision);
        Assert.Equal(3, log.LastRevision);
        Assert.Equal(new[] { Uid1, Uid2, Uid3 }.Select(Guid.Parse), log.Edits.Select(edit => edit.RevisionId));
        Assert.Equal(["before", "after", "before"], log.Edits.Select(edit => edit.Edit.Value.RawValue));

        static string Change(string value) =>
            $"""<c r="B2"><c t="inlineStr"><is><x:t>{value}</x:t></is></c></c><l ur="vba"/>""";
    }

    [Fact]
    public void Reads_utf8_bom_and_a_string_across_buffer_boundaries()
    {
        var parts = Parts();
        string value = new string('a', 1023) + "📄" + new string('b', 2048);
        string edit = $"""<c r="A1"><c t="inlineStr"><is><x:t>{value}</x:t></is></c></c>""";
        var xml = StreamXml(Record(1, Uid1, Sheet, edit));
        parts[Stream1] = Pack([.. Encoding.UTF8.Preamble, .. Encoding.UTF8.GetBytes(xml)], 8);

        Assert.Equal(ExcelCellValue.String(value), Assert.Single(Read(parts).Edits).Edit.Value);
    }

    [Theory]
    [InlineData(Types)]
    [InlineData(RootRels)]
    [InlineData(Workbook)]
    [InlineData(WorkbookRels)]
    [InlineData(Index)]
    [InlineData(IndexRels)]
    [InlineData(Stream1)]
    public void Rejects_each_missing_part(string path)
    {
        var parts = Parts();
        parts.Remove(path);

        Assert.Throws<InvalidDataException>(() => Read(parts));
    }

    [Theory]
    [InlineData("alt/xl/revisionEx/revStream9.xml")]
    [InlineData("alt/xl/RevisionEx/revStream1.xml")]
    [InlineData("main/xl/workbook.xml")]
    public void Rejects_unreferenced_or_noncanonical_parts(string path)
    {
        var parts = Parts();
        parts.Add(path, Part(""));

        Assert.Throws<InvalidDataException>(() => Read(parts));
    }

    [Theory]
    [InlineData("../revStream1.xml")]
    [InlineData("revStream%31.xml")]
    [InlineData("revStream01.xml")]
    [InlineData("revStream2.xml")]
    [InlineData("https://example.invalid/revStream1.xml")]
    public void Rejects_invalid_stream_targets(string target)
    {
        var parts = Parts();
        parts[IndexRels] = Part(Relationships(Relationship(1, RevisionRels + "/revStream", target)));

        Assert.Throws<InvalidDataException>(() => Read(parts));
    }

    [Fact]
    public void Rejects_external_relationships_even_with_the_expected_target()
    {
        var parts = Parts();
        parts[IndexRels] = Part(Relationships(Relationship(1, RevisionRels + "/revStream", "revStream1.xml")
            .Replace("/>", """ TargetMode="External"/>""")));

        Assert.Throws<InvalidDataException>(() => Read(parts));
    }

    [Theory]
    [InlineData(2, 1, Uid1)]
    [InlineData(1, 2, Uid1)]
    [InlineData(1, 1, Uid2)]
    public void Rejects_mismatched_index_and_stream(long recordNumber, long indexedEnd, string indexedEndId)
    {
        var parts = Parts();
        parts[Index] = Part(IndexXml(1, indexedEnd, 0, Header(1, 1, indexedEnd, Uid1, indexedEndId)));
        parts[Stream1] = Part(StreamXml(Record(recordNumber, Uid1, Sheet, InlineEdit)));

        Assert.Throws<InvalidDataException>(() => Read(parts));
    }

    [Fact]
    public void Rejects_a_gap_or_duplicate_id_in_retained_records()
    {
        var parts = Parts();
        parts[Index] = Part(IndexXml(1, 2, 0, Header(1, 1, 2, Uid1, Uid1)));
        foreach (long secondRevision in new[] { 2L, 3L })
        {
            parts[Stream1] = Part(StreamXml(
                Record(1, Uid1, Sheet, InlineEdit) + Record(secondRevision, Uid1, Sheet, InlineEdit)));
            Assert.Throws<InvalidDataException>(() => Read(parts));
        }
    }

    [Theory]
    [InlineData("""<c r="A1"><c><f>1+1</f><v>2</v></c></c>""")]
    [InlineData("""<c r="A1"><c t="s"><v>0</v></c></c>""")]
    [InlineData("""<c r="A1"><c s="4"><v>1</v></c></c>""")]
    [InlineData("""<c r="A1"><c t="inlineStr"><is><x:t>_xD800_</x:t></is></c></c>""")]
    [InlineData("""<c r="A1"><c><v>1e9999</v></c></c>""")]
    [InlineData("""<c r="A1"><c/><c><v>1</v></c></c>""")]
    [InlineData("""<c r="XFE1"><c/></c>""")]
    [InlineData("""<c r="A1:A2"><c/></c>""")]
    [InlineData("""<c r="A1"><c/></c><undo><c r="A1"><c/></c></undo>""")]
    [InlineData("""<unknown/>""")]
    public void Rejects_unknown_revision_operations(string operation)
    {
        var parts = Parts();
        parts[Stream1] = Part(StreamXml(Record(1, Uid1, Sheet, operation)));

        Assert.Throws<InvalidDataException>(() => Read(parts));
    }

    [Theory]
    [InlineData("doctype")]
    [InlineData("declaration")]
    [InlineData("utf16")]
    [InlineData("utf16 bom")]
    [InlineData("invalid utf8")]
    [InlineData("depth")]
    [InlineData("cell text length")]
    public void Rejects_unsafe_or_non_utf8_xml(string variant)
    {
        var xml = StreamXml(Record(1, Uid1, Sheet, InlineEdit));
        var part = variant switch
        {
            "doctype" => Part("""<!DOCTYPE revStream [<!ENTITY x SYSTEM "file:///unused">]>""" + xml),
            "declaration" => Part("""<?xml version="1.0" encoding="UTF-16"?>""" + xml),
            "utf16" => Pack(Encoding.Unicode.GetBytes(xml), 0),
            "utf16 bom" => Pack([.. Encoding.Unicode.Preamble, .. Encoding.Unicode.GetBytes(xml)], 0),
            "invalid utf8" => Pack([.. Encoding.UTF8.GetBytes(xml), 0xff], 0),
            "depth" => Part(StreamXml(string.Concat(Enumerable.Repeat("<z>", 9)) +
                string.Concat(Enumerable.Repeat("</z>", 9)))),
            "cell text length" => Part(xml.Replace("a&amp;b_x000D_", new string('a', 32_768))),
            _ => throw new ArgumentOutOfRangeException(nameof(variant))
        };
        var parts = Parts();
        parts[Stream1] = part;

        Assert.Throws<InvalidDataException>(() => Read(parts));
    }

    [Theory]
    [InlineData("crc")]
    [InlineData("method")]
    [InlineData("compressed length")]
    [InlineData("short declared output")]
    [InlineData("long declared output")]
    [InlineData("truncated deflate")]
    [InlineData("trailing bytes")]
    public void Rejects_bad_zip_member(string variant)
    {
        var parts = Parts();
        var bytes = Encoding.UTF8.GetBytes(StreamXml(Record(1, Uid1, Sheet, InlineEdit)));
        var compressed = Compress(bytes);
        uint crc = Crc32.HashToUInt32(bytes);
        uint size = (uint)bytes.Length, length = (uint)compressed.Length;
        parts[Stream1] = variant switch
        {
            "crc" => RawPart(compressed, 8, ~crc, size, length),
            "method" => RawPart(compressed, 9, crc, size, length),
            "compressed length" => RawPart(compressed, 8, crc, size, length + 1),
            "short declared output" => RawPart(compressed, 8, crc, size - 1, length),
            "long declared output" => RawPart(compressed, 8, crc, size + 1, length),
            "truncated deflate" => RawPart(compressed[..^1], 8, crc, size, length - 1),
            "trailing bytes" => RawPart([.. compressed, 1], 8, crc, size, length + 1),
            _ => throw new ArgumentOutOfRangeException(nameof(variant))
        };

        Assert.Throws<InvalidDataException>(() => Read(parts));
    }

    [Fact]
    public void Rejects_oversized_part_before_opening_it_and_honors_cancellation()
    {
        var parts = Parts();
        parts[Stream1] = CreatePart(8, 0, 2 * 1024 * 1024, 1, () => throw new InvalidOperationException());

        Assert.Throws<InvalidDataException>(() => Read(parts));
        Assert.Throws<OperationCanceledException>(() => OcsExcelLog.Read(parts, new CancellationToken(true)));
    }

    private static OcsExcelLog Read(Dictionary<string, OcsLogPart> parts) => OcsExcelLog.Read(parts, CancellationToken.None);

    private static Dictionary<string, OcsLogPart> Parts(ushort method = 8, long saved = 0, bool bothStreams = false)
    {
        const string types = """
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
              <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
              <Default Extension="xml" ContentType="application/xml"/>
              <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
              <Override PartName="/xl/revisionEx/revIndex.xml" ContentType="application/vnd.ms-excel.revexindex+xml"/>
              <Override PartName="/xl/revisionEx/revStream1.xml" ContentType="application/vnd.ms-excel.revexstream+xml"/>
            """;
        const string stream2Type = """<Override PartName="/xl/revisionEx/revStream2.xml" ContentType="application/vnd.ms-excel.revexstream+xml"/>""";
        return new(StringComparer.Ordinal)
        {
            [Types] = Part(types + (bothStreams ? stream2Type : "") + "</Types>", method),
            [RootRels] = Part(Relationships(Relationship(1, OfficeRels + "/officeDocument", "xl/workbook.xml")), method),
            [Workbook] = Part("", method),
            [WorkbookRels] = Part(Relationships(Relationship(1, RevisionRels + "/revIndex", "revisionEx/revIndex.xml")), method),
            [Index] = Part(IndexXml(1, 1, saved, Header(1, 1, 1, Uid1, Uid1)), method),
            [IndexRels] = Part(Relationships(Relationship(1, RevisionRels + "/revStream", "revStream1.xml") +
                (bothStreams ? Relationship(2, RevisionRels + "/revStream", "revStream2.xml") : "")), method),
            [Stream1] = Part(StreamXml(Record(1, Uid1, EmptySheet, InlineEdit)), method)
        };
    }

    private static string Relationships(string content) =>
        $"""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{content}</Relationships>""";

    private static string Relationship(int id, string type, string target) =>
        $"""<Relationship Id="rId{id}" Type="{type}" Target="{target}"/>""";

    private static string IndexXml(long start, long end, long saved, string headers) =>
        $"""<revHdrs xmlns="{RevisionNs}" xmlns:r="{OfficeRels}" minRev="{start}" maxRev="{end}" docId="test-document" endpointId="{Sheet}" savedRev="{saved}">{headers}</revHdrs>""";

    private static string Header(int id, long start, long end, string firstId, string lastId) =>
        $"""<hdr r:id="rId{id}" minRev="{start}" maxRev="{end}" minRevUid="{firstId}" maxRevUid="{lastId}" time="2026-01-02T03:04:05" flags="0"/>""";

    private static string StreamXml(string records) =>
        $"""<revStream xmlns="{RevisionNs}" xmlns:x="{SheetNs}">{records}</revStream>""";

    private static string Record(long revision, string uid, string sheet, string operation) =>
        $"""<xrr rev="{revision}" uid="{uid}" sh="{sheet}" genVer="47" genBld="16.0.0.0" author="Example" time="2026-01-02T03:04:05">{operation}</xrr>""";

    private static OcsLogPart Part(string value, ushort method = 8) => Pack(Encoding.UTF8.GetBytes(value), method);

    private static OcsLogPart Pack(byte[] bytes, ushort method)
    {
        // Native Excel uses the two-byte empty final DEFLATE block for the alternate workbook.
        byte[] packed = method == 0 ? bytes : bytes.Length == 0 ? [0x03, 0x00] : Compress(bytes);
        return RawPart(packed, method, Crc32.HashToUInt32(bytes), (uint)bytes.Length, (uint)packed.Length);
    }

    private static OcsLogPart RawPart(byte[] bytes, ushort method, uint crc, uint size, uint compressedSize) =>
        CreatePart(method, crc, size, compressedSize, () => new MemoryStream(bytes, writable: false));

    private static OcsLogPart CreatePart(ushort method, uint crc, uint size, uint compressedSize, Func<Stream> open) =>
        new(new OcsZipAttributes(method, crc, size, compressedSize), open);

    private static byte[] Compress(byte[] bytes)
    {
        using var output = new MemoryStream();
        using (var deflate = new DeflateStream(output, CompressionLevel.Fastest, leaveOpen: true))
            deflate.Write(bytes);
        return output.ToArray();
    }
}
