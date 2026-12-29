using System.Buffers.Binary;
using System.Text;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.FssHttpB.Tests;

public sealed partial class OcsWordBinaryReaderTests
{
    private const int TextStart = 2048;
    private const int SectionStart = 3072;
    private const int CharacterPage = 3584;
    private const int ParagraphPage = 4096;
    private const int SectionTable = 0;
    private const int CharacterTable = 20;
    private const int ParagraphTable = 32;
    private const int Clx = 44;

    [Fact]
    public void ReadsNativeParagraphsAndIgnoresSaveIdentifiers()
    {
        var streams = MakeBinary(native: true, [(TextStart, "Hi\t\v\u0093\r\r", true)],
            [(TextStart, TextStart + 5, [0x16, 0x68, 0x10, 0, 0, 0, 0x35, 0x08, 0x81]),
             (TextStart + 5, TextStart + 6, [0x36, 0x08, 1]),
             (TextStart + 6, TextStart + 7, [])],
            [(TextStart, TextStart + 6, [0, 1, 0, 0]),
             (TextStart + 6, TextStart + 7, [3, 0, 0, 0x61, 0x24, 3])]);

        var document = ReadWithNativeParids(streams, 5, 6);

        Assert.Collection(document.Paragraphs,
            paragraph =>
            {
                Assert.Equal(new OcsWordRun("Hi\t\v“", new(Bold: true)), Assert.Single(paragraph.Runs));
                Assert.Equal(new OcsWordStyle(Italic: true), paragraph.Mark);
                Assert.Equal(OcsWordAlignment.Left, paragraph.Alignment);
            },
            paragraph =>
            {
                Assert.Empty(paragraph.Runs);
                Assert.Equal(default, paragraph.Mark);
                Assert.Equal(OcsWordAlignment.Justify, paragraph.Alignment);
            });
    }

    [Fact]
    public void ReadsReorderedPiecesAndKeepsFormattingInLogicalOrder()
    {
        const int boundary = TextStart + 2;
        var streams = MakeBinary(native: false, [(boundary, "🙂\r", false), (TextStart, "X\r", true)],
            [(TextStart, boundary, []), (boundary, boundary + 6, [0x37, 0x08, 1])],
            [(TextStart, boundary, []), (boundary, boundary + 6, [3, 0, 0, 0x03, 0x24, 2])]);

        var document = Read(streams);

        Assert.Collection(document.Paragraphs,
            paragraph =>
            {
                Assert.Equal(new OcsWordRun("🙂", new(Strike: true)), Assert.Single(paragraph.Runs));
                Assert.True(paragraph.Mark.Strike);
                Assert.Equal(OcsWordAlignment.Right, paragraph.Alignment);
            },
            paragraph => Assert.Equal("X", Assert.Single(paragraph.Runs).Text));
    }

    [Fact]
    public void ReadsPageGeometryIncludingSignedMargins()
    {
        byte[] sepx =
        [
            0x1D, 0x30, 2, // landscape
            0x1F, 0xB0, 0x80, 0x3E,
            0x20, 0xB0, 0xE0, 0x2E,
            0x23, 0x90, 0x9C, 0xFF, // fixed top margin, -100
            0x18, 0xB0, 0xC8, 0x00,
            0x25, 0xB0, 0x28, 0x00,
            0x0C, 0x90, 0xA4, 0x01,
            0x31, 0x90, 0x04, 0x01
        ];
        var document = Read(Simple(sepx: sepx));

        Assert.Equal(new(16000, 12000, true, Top: -100, Footer: 200,
            Gutter: 40, ColumnSpace: 420, LinePitch: 260), document.Section);
    }

    [Fact]
    public void RoundTripsWriterFormattingAndMultiplePages()
    {
        var styles = new[]
        {
            new OcsWordStyle(Bold: true, Italic: true, Underline: true, Strike: true, HalfPoints: 1638,
                ColorRgb: 0x3157AB),
            new OcsWordStyle(ColorRgb: 0)
        };
        var original = new OcsWordDocument(Enumerable.Range(0, 110)
            .Select(i => new OcsWordParagraph(
                [new OcsWordRun($"abc{i} α\t\v🙂", styles[i % 2])],
                styles[(i + 1) % 2], (OcsWordAlignment)(i % 4)))
            .ToArray());
        var decoded = RoundTripWriter(original);

        Assert.Equal(original.Section, decoded.Section);
        Assert.Equal(original.Paragraphs.Length, decoded.Paragraphs.Length);
        for (int i = 0; i < original.Paragraphs.Length; i++)
        {
            Assert.Equal(original.Paragraphs[i].Runs, decoded.Paragraphs[i].Runs);
            Assert.Equal(original.Paragraphs[i].Mark, decoded.Paragraphs[i].Mark);
            Assert.Equal(original.Paragraphs[i].Alignment, decoded.Paragraphs[i].Alignment);
        }
    }

    [Fact]
    public void DoesNotSplitASurrogateToMeetTheRunLimit()
    {
        string prefix = new('X', OcsWordDocument.MaxRunCharacters - 1);
        var original = new OcsWordDocument([new([new(prefix), new("🙂")])]);
        var decoded = RoundTripWriter(original);

        Assert.Equal(original.Paragraphs[0].Runs, Assert.Single(decoded.Paragraphs).Runs);
    }

    private static OcsWordDocument RoundTripWriter(OcsWordDocument original)
    {
        using var word = new MemoryStream();
        using var table = new MemoryStream();
        using var styles = new MemoryStream();
        using var fonts = new MemoryStream();
        using var dop = new MemoryStream();
        using var parids = new MemoryStream();
        OcsWordBinaryWriter.Write(original, new(word, table, styles, fonts, dop, parids), CancellationToken.None);
        return OcsWordBinaryReader.Read(word, table, CancellationToken.None, Open, original.Defaults);

        Stream? Open(string name) => name switch
        {
            "Stsh" => new MemoryStream(styles.ToArray(), writable: false),
            "Sttbfffn" => new MemoryStream(fonts.ToArray(), writable: false),
            "Dop" => new MemoryStream(dop.ToArray(), writable: false),
            "Parids" => new MemoryStream(parids.ToArray(), writable: false),
            _ => null
        };
    }

    [Theory]
    [InlineData("FIB story without matching pieces or PLC")]
    [InlineData("FIB negative story length")]
    [InlineData("FIB extended version")]
    [InlineData("FIB table range")]
    [InlineData("FIB external offset")]
    [InlineData("FIB section overlap")]
    [InlineData("FIB table selection")]
    [InlineData("field table")]
    [InlineData("section page width")]
    [InlineData("CLX trailer")]
    [InlineData("CLX piece properties")]
    [InlineData("CLX CP count")]
    [InlineData("CLX text reference")]
    [InlineData("FKP overlapping text")]
    [InlineData("FKP out of bounds")]
    [InlineData("FKP range mismatch")]
    [InlineData("FKP table overlap")]
    [InlineData("FKP boundary bisects UTF-16")]
    [InlineData("missing paragraph mark")]
    [InlineData("text field marker")]
    [InlineData("unpaired surrogate")]
    public void RejectsMalformedBinary(string change)
    {
        var streams = Simple(native: true, sepx: [0x0B, 0x50, 0, 0]);
        switch (change)
        {
            case "FIB story without matching pieces or PLC": SetDword(streams.Word, 84, 1); break;
            case "FIB negative story length": SetDword(streams.Word, 84, -1); break;
            case "FIB extended version": SetWord(streams.Word, 156 + 200 * 8, 0x112); break;
            case "FIB table range": SetPair(streams.Word, 33, int.MaxValue, 1); break;
            case "FIB external offset": SetPair(streams.Word, 1, 1, 1); break;
            case "FIB section overlap": SetPair(streams.Word, 6, CharacterTable, 20); break;
            case "FIB table selection": SetWord(streams.Word, 10, 0x0200); break;
            case "field table": SetPair(streams.Word, 16, 0, 4); break;
            case "section page width": SetWord(streams.Word, SectionStart + 2, 0xB01F); break;
            case "CLX trailer": streams.Table[Clx + 21] = 1; break;
            case "CLX piece properties": SetWord(streams.Table, Clx + 19, 2); break;
            case "CLX CP count": SetDword(streams.Table, Clx + 9, 3); break;
            case "CLX text reference": SetDword(streams.Table, Clx + 15, 0); break;
            case "FKP overlapping text": SetDword(streams.Table, CharacterTable + 8, TextStart / 512); break;
            case "FKP out of bounds": SetDword(streams.Table, CharacterTable + 8, int.MaxValue); break;
            case "FKP range mismatch": SetDword(streams.Word, CharacterPage + 4, TextStart + 2); break;
            case "FKP table overlap": streams.Word[CharacterPage + 8] = 1; break;
            case "FKP boundary bisects UTF-16":
                streams.Word[CharacterPage + 511] = 2;
                SetDword(streams.Word, CharacterPage + 4, TextStart + 1);
                SetDword(streams.Word, CharacterPage + 8, TextStart + 4);
                break;
            case "missing paragraph mark": SetWord(streams.Word, TextStart + 2, 'Z'); break;
            case "text field marker": SetWord(streams.Word, TextStart, 0x0013); break;
            case "unpaired surrogate": SetWord(streams.Word, TextStart, 0xD800); break;
        }

        Assert.Throws<InvalidDataException>(() => Read(streams));
    }

    [Fact]
    public void ClassifiesRecognizedUnrepresentedFormatting()
    {
        Assert.Throws<OcsWordUnsupportedFeatureException>(() => Read(Simple(sepx: [0x0B, 0x50, 1, 0])));
        Assert.Throws<OcsWordUnsupportedFeatureException>(() => Read(Simple(chpx: [0x35, 0x08, 1, 0x5C, 0x08, 0])));
        Assert.Throws<OcsWordUnsupportedFeatureException>(() => Read(Simple(chpx: [0x36, 0x08, 1, 0x5D, 0x08, 0])));
        Assert.Throws<OcsWordUnsupportedFeatureException>(() => Read(Simple(chpx: [0x43, 0x4A, 24, 0, 0x61, 0x4A, 26, 0])));
        Assert.Throws<OcsWordUnsupportedFeatureException>(() => Read(Simple(papx: [3, 0, 0, 0x61, 0x24, 4])));
    }

    [Fact]
    public void RejectsRevisionsInvalidOperandsAndUnresolvedStyles()
    {
        Assert.Throws<InvalidDataException>(() => Read(Simple(chpx: [0x17, 0x68, 1, 0, 0, 0])));
        Assert.Throws<InvalidDataException>(() => Read(Simple(chpx: [0x43, 0x4A, 0x67, 0x06])));
        Assert.Throws<InvalidDataException>(() => Read(Simple(papx: [0, 1, 1, 0]))); // No style catalog.
        Assert.Throws<InvalidDataException>(() => Read(Simple(papx: [3, 0, 0, 0x61, 0x24, 10])));
        Assert.Throws<InvalidDataException>(() => Read(Simple(sepx: [0x0B, 0x50, 44, 0])));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReadsAnEmptyDrawingShellAndRejectsAPaintedBackground(bool painted)
    {
        var streams = Simple();
        var groupInfo = new byte[16];
        SetDword(groupInfo, 4, 1); // The cluster count includes a reserved entry.
        var rootShape = new byte[8];
        SetDword(rootShape, 4, 5); // Topmost group shape.
        var backgroundShape = new byte[8];
        SetDword(backgroundShape, 4, 0xC00); // Background shape with a shape type.
        var options = new byte[12];
        SetWord(options, 0, 0x01BF);
        SetDword(options, 2, painted ? 0x00100010 : 0x00100000); // Background fill.
        SetWord(options, 6, 0x01FF);
        SetDword(options, 8, 0x00080000); // No stroke.

        var root = ArtRecord(0xF004, 15,
            [.. ArtRecord(0xF009, 1, new byte[16]), .. ArtRecord(0xF00A, 2, rootShape)]);
        var background = ArtRecord(0xF004, 15,
            [.. ArtRecord(0xF00A, 0x12, backgroundShape), .. ArtRecord(0xF00B, 0x23, options)]);
        byte[] content =
        [
            .. ArtRecord(0xF000, 15, ArtRecord(0xF006, 0, groupInfo)), 0,
            .. ArtRecord(0xF002, 15,
                [.. ArtRecord(0xF008, 0, new byte[8]), .. ArtRecord(0xF003, 15, root), .. background])
        ];
        SetPair(streams.Word, 50, streams.Table.Length, content.Length);
        byte[] table = [.. streams.Table, .. content];

        if (painted)
            Assert.Throws<InvalidDataException>(() => Read((streams.Word, table)));
        else
            Assert.Equal("X", Assert.Single(Assert.Single(Read((streams.Word, table)).Paragraphs).Runs).Text);
    }

    [Fact]
    public void RejectsTruncatedAndOversizeStreamsAndHonorsCancellation()
    {
        var streams = Simple();
        Assert.Throws<InvalidDataException>(() => Read((streams.Word[..^1], streams.Table)));
        Assert.Throws<InvalidDataException>(() => Read((streams.Word, streams.Table[..^1])));
        using var word = new MemoryStream(streams.Word, writable: false);
        using var table = new MemoryStream(new byte[OcsWordDocument.MaxStreamBytes + 1], writable: false);
        Assert.Throws<InvalidDataException>(() => OcsWordBinaryReader.Read(word, table, CancellationToken.None));
        Assert.Throws<OperationCanceledException>(() => OcsWordBinaryReader.Read(word, table, new(true)));
    }

    [Fact]
    public void ReadsScriptSpecificFontIndicesFromTheNativeFontTable()
    {
        var document = Read(Simple(native: true, chpx:
            [0x4F, 0x4A, 0, 0, 0x50, 0x4A, 0, 0, 0x6F, 0x28, 1]));
        var paragraph = Assert.Single(document.Paragraphs);
        var face = new OcsWordDefaults().FontName;
        var fonts = new OcsWordFonts(Ascii: face, EastAsia: face, Hint: OcsWordFontHint.EastAsia);
        Assert.Equal(fonts, Assert.Single(paragraph.Runs).Style.Fonts);
        Assert.Equal(fonts, paragraph.Mark.Fonts);
    }

    [Fact]
    public void RejectsMissingFontsAndUnknownScriptHints()
    {
        Assert.Throws<InvalidDataException>(() => Read(Simple(native: true, chpx: [0x51, 0x4A, 1, 0])));
        Assert.Throws<InvalidDataException>(() => Read(Simple(native: true, chpx: [0x6F, 0x28, 3])));
        Assert.Throws<InvalidDataException>(() => Read(Simple(chpx: [0x4F, 0x4A, 0, 0])));
    }

    private static (byte[] Word, byte[] Table) Simple(bool native = false, byte[]? sepx = null,
        byte[]? chpx = null, byte[]? papx = null) =>
        MakeBinary(native, [(TextStart, "X\r", false)], [(TextStart, TextStart + 4, chpx ?? [])],
            [(TextStart, TextStart + 4, papx ?? [])], sepx);

    private static OcsWordDocument Read((byte[] Word, byte[] Table) streams)
    {
        using var word = new MemoryStream(streams.Word, writable: false);
        using var table = new MemoryStream(streams.Table, writable: false);
        return OcsWordBinaryReader.Read(word, table, CancellationToken.None, OpenTestExternal);
    }

    private static (byte[] Word, byte[] Table) MakeBinary(bool native,
        (int Fc, string Text, bool Compressed)[] pieces,
        (int Start, int End, byte[] Data)[] characterRanges,
        (int Start, int End, byte[] Data)[] paragraphRanges, byte[]? sepx = null)
    {
        int ccpText = pieces.Sum(piece => piece.Text.Length);
        int clxLength = 9 + pieces.Length * 12 + (native ? 4 : 0);
        int pairs = native ? 200 : 93;
        var word = new byte[ParagraphPage + 512];
        var table = new byte[Clx + clxLength];

        SetWord(word, 0, 0xA5EC);
        SetWord(word, 2, native ? 0x0147 : 0x00C1);
        SetWord(word, 10, 0x1200);
        SetWord(word, 12, 0x00BF);
        SetWord(word, 32, 14);
        SetWord(word, 62, 22);
        SetDword(word, 64, word.Length);
        SetDword(word, 76, ccpText);
        SetWord(word, 152, pairs);
        if (native)
        {
            SetWord(word, 154 + pairs * 8, 5);
            SetWord(word, 156 + pairs * 8, 0x0147);
            foreach (var (_, (slot, bytes)) in RequiredNativeMetadata)
                SetPair(word, slot, 0, bytes.Length);
        }

        SetPair(word, 6, SectionTable, 20);
        SetPair(word, 12, CharacterTable, 12);
        SetPair(word, 13, ParagraphTable, 12);
        SetPair(word, 33, Clx, clxLength);
        SetDword(table, SectionTable + 4, ccpText + (native ? 2 : 0));
        SetDword(table, SectionTable + 10, sepx is null ? -1 : SectionStart);
        if (sepx is not null)
        {
            SetWord(word, SectionStart, sepx.Length);
            sepx.CopyTo(word, SectionStart + 2);
        }

        table[Clx] = 2;
        SetDword(table, Clx + 1, clxLength - 5);
        int cp = 0;
        for (int i = 0; i < pieces.Length; i++)
        {
            var (fc, text, compressed) = pieces[i];
            (compressed ? Encoding.Latin1 : Encoding.Unicode).GetBytes(text).CopyTo(word, fc);
            cp += text.Length;
            SetDword(table, Clx + 5 + (i + 1) * 4, cp);
            int descriptor = Clx + 5 + (pieces.Length + 1) * 4 + i * 8;
            SetDword(table, descriptor + 2, compressed ? (0x40000000 | fc * 2) : fc);
        }

        SetFormattingPage(word, table, CharacterPage, CharacterTable, characterRanges, 1);
        SetFormattingPage(word, table, ParagraphPage, ParagraphTable, paragraphRanges, 13);
        return (word, table);
    }

    private static void SetFormattingPage(byte[] word, byte[] table, int page, int index,
        (int Start, int End, byte[] Data)[] ranges, int entryWidth)
    {
        SetDword(table, index, ranges[0].Start);
        SetDword(table, index + 4, ranges[^1].End);
        SetDword(table, index + 8, page / 512);
        word[page + 511] = (byte)ranges.Length;
        SetDword(word, page + ranges.Length * 4, ranges[^1].End);
        int recordIndex = page + (ranges.Length + 1) * 4;
        int offset = 510;
        for (int i = 0; i < ranges.Length; i++)
        {
            SetDword(word, page + i * 4, ranges[i].Start);
            var data = ranges[i].Data;
            if (data.Length == 0)
                continue;
            bool chpx = entryWidth == 1;
            offset = (offset - data.Length - (chpx ? 1 : 0)) & ~1;
            word[recordIndex + i * entryWidth] = (byte)(offset / 2);
            if (chpx)
                word[page + offset] = (byte)data.Length;
            data.CopyTo(word, page + offset + (chpx ? 1 : 0));
        }
    }

    private static void SetPair(byte[] word, int pair, int offset, int length)
    {
        SetDword(word, 154 + pair * 8, offset);
        SetDword(word, 158 + pair * 8, length);
    }

    private static byte[] ArtRecord(int type, int versionAndInstance, byte[] payload)
    {
        var bytes = new byte[8 + payload.Length];
        SetWord(bytes, 0, versionAndInstance);
        SetWord(bytes, 2, type);
        SetDword(bytes, 4, payload.Length);
        payload.CopyTo(bytes, 8);
        return bytes;
    }

    private static void SetDword(byte[] bytes, int offset, int value) =>
        BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(offset), value);

    private static void SetWord(byte[] bytes, int offset, int value) =>
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(offset), (ushort)value);
}
