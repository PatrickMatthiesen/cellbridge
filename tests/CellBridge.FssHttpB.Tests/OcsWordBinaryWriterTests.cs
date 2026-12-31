using System.Buffers.Binary;
using System.Text;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.FssHttpB.Tests;

public sealed partial class OcsWordBinaryWriterTests
{
    [Fact]
    public void WritesDeterministicFibPieceTableAndFormattingToForwardOnlyStreams()
    {
        var rich = new OcsWordStyle(Bold: true, Italic: true, Underline: true, Strike: true,
            HalfPoints: 31, ColorRgb: 0x1265AC);
        var firstRun = new string('a', 255) + "😀漢\t\v";
        OcsWordDocument document = new([
            new([new(firstRun, rich), new("plain")], new(Italic: true), OcsWordAlignment.Center),
            new([], new(Strike: true), OcsWordAlignment.Right),
            new([new("last")], default, OcsWordAlignment.Justify)
        ]);
        var streams = Write(document);
        var (word, table) = (streams.Word, streams.Table);
        var again = Write(document);
        Assert.Equal(word, again.Word);
        Assert.Equal(table, again.Table);
        Assert.Equal(streams.Styles, again.Styles);
        Assert.Equal(streams.Fonts, again.Fonts);
        Assert.Equal(streams.Dop, again.Dop);
        Assert.Equal(streams.Parids, again.Parids);

        Assert.Equal(0xA5EC, U16(word, 0));
        Assert.Equal(0x0147, U16(word, 2));
        Assert.Equal(0x0135, U16(word, 12));
        Assert.Equal(0x1200, U16(word, 10));
        Assert.Equal(word.Length, I32(word, 64));
        Assert.Equal(200, U16(word, 152));
        Assert.Equal(5, U16(word, 1754));
        Assert.Equal(0x0147, U16(word, 1756));
        Assert.Equal(new byte[8], word[1758..1766]);
        var text = firstRun + "plain\r\rlast\r";
        Assert.Equal(text.Length, I32(word, 76));

        var clx = TableEntry(word, table, 33);
        Assert.Equal(25, clx.Length);
        Assert.Equal(2, clx[0]);
        Assert.Equal(20, I32(clx, 1));
        Assert.Equal(0, I32(clx, 5));
        Assert.Equal(text.Length, I32(clx, 9));
        Assert.Equal(0, U16(clx, 13));
        var textOffset = I32(clx, 15);
        Assert.Equal(2048, textOffset);
        Assert.Equal(textOffset, I32(word, 24));
        Assert.Equal(0, U16(clx, 19));
        Assert.Equal(0, I32(clx, 21));
        Assert.Equal(text, Encoding.Unicode.GetString(word, textOffset, text.Length * 2));

        var chpx = ReadFormatting(word, table, textOffset, text.Length * 2, paragraph: false);
        byte[] allProperties = [
            0x35, 0x08, 1, 0x36, 0x08, 1, 0x37, 0x08, 1, 0x3E, 0x2A, 1,
            0x43, 0x4A, 31, 0, 0x5C, 0x08, 1, 0x5D, 0x08, 1, 0x61, 0x4A, 31, 0,
            0x70, 0x68, 0x12, 0x65, 0xAC, 0
        ];
        Assert.Equal(firstRun.Length, chpx[0].End);
        Assert.Equal(allProperties, chpx[0].Properties);
        Assert.Empty(chpx[1].Properties);
        Assert.Equal(firstRun.Length + 5, chpx[2].Start);
        Assert.Equal(firstRun.Length + 6, chpx[2].End);
        Assert.Equal(new byte[] { 0x36, 0x08, 1, 0x5D, 0x08, 1 }, chpx[2].Properties);
        Assert.Equal(new byte[] { 0x37, 0x08, 1 }, chpx[3].Properties);
        Assert.Empty(chpx[4].Properties);

        var papx = ReadFormatting(word, table, textOffset, text.Length * 2, paragraph: true);
        Assert.Equal(3, papx.Count);
        for (var i = 0; i < papx.Count; i++)
        {
            Assert.Equal(new byte[] { 0, 0, 0x61, 0x24, (byte)(i + 1) }, papx[i].Properties);
            Assert.Equal('\r', text[papx[i].End - 1]);
        }

        var section = TableEntry(word, table, 6);
        Assert.Equal(20, section.Length);
        Assert.Equal(0, I32(section, 0));
        Assert.Equal(text.Length, I32(section, 4));
        var sepx = I32(section, 10);
        Assert.Equal(47, U16(word, sepx));
        Assert.Equal(word.Length, sepx + 2 + U16(word, sepx));
        Assert.Equal(document.Section, ReadSection(word, table));

        var stylesheet = streams.Styles;
        var normal = 2 + U16(stylesheet, 0);
        Assert.Equal(15, U16(stylesheet, 2));
        int defaults = 24 + U16(stylesheet, 8) * U16(stylesheet, 22);
        Assert.Equal(normal, defaults + 8);
        Assert.Equal(0, I32(stylesheet, defaults));
        Assert.Equal(0, I32(stylesheet, defaults + 4));
        Assert.Equal(0xFFF1, U16(stylesheet, normal + 4));
        Assert.Equal("Normal", Encoding.Unicode.GetString(stylesheet, normal + 14, 12));
        var fonts = streams.Fonts;
        Assert.Equal(1, U16(fonts, 0));
        Assert.Equal(fonts.Length, 5 + fonts[4]);
        Assert.Equal(document.Defaults.FontName + "\0", Encoding.Unicode.GetString(fonts.AsSpan(44)));
        Assert.Equal(720, U16(streams.Dop, 10));

        var offset = 0;
        foreach (var slot in new[] { 6, 12, 13, 32, 33 })
        {
            Assert.Equal(offset, I32(word, 154 + slot * 8));
            offset += I32(word, 158 + slot * 8);
        }
        Assert.Equal(table.Length, offset);
        foreach (var (slot, part) in new[]
        {
            (0, streams.Styles), (1, streams.Styles), (15, streams.Fonts),
            (31, streams.Dop), (183, streams.Parids)
        })
        {
            Assert.Equal(0, I32(word, 154 + slot * 8));
            Assert.Equal(part.Length, I32(word, 158 + slot * 8));
        }

        var roundTrip = Read(streams, document.Defaults);
        Assert.Equal(document.Paragraphs.Length, roundTrip.Paragraphs.Length);
        for (var i = 0; i < document.Paragraphs.Length; i++)
        {
            Assert.Equal(document.Paragraphs[i].Runs, roundTrip.Paragraphs[i].Runs);
            Assert.Equal(document.Paragraphs[i].Mark, roundTrip.Paragraphs[i].Mark);
            Assert.Equal(document.Paragraphs[i].Alignment, roundTrip.Paragraphs[i].Alignment);
        }
    }

    [Fact]
    public void WritesMoreThanOnePageOfCharacterAndParagraphFormatting()
    {
        var paragraphs = Enumerable.Range(0, 120)
            .Select(i => new OcsWordParagraph([new("A", new(ColorRgb: (uint)i))]))
            .ToArray();
        var streams = Write(new(paragraphs));
        var chpx = ReadFormatting(streams.Word, streams.Table, 2048, 480, paragraph: false);
        var papx = ReadFormatting(streams.Word, streams.Table, 2048, 480, paragraph: true);
        Assert.Equal(240, chpx.Count);
        Assert.Equal(120, papx.Count);
        for (var i = 0; i < paragraphs.Length; i++)
        {
            Assert.Equal(2 * i, chpx[2 * i].Start);
            Assert.Equal(new byte[] { 0x70, 0x68, 0, 0, (byte)i, 0 }, chpx[2 * i].Properties);
            Assert.Empty(chpx[2 * i + 1].Properties);
            Assert.Equal(chpx[2 * i + 1].End, papx[i].End);
            Assert.Equal(new byte[] { 0, 0 }, papx[i].Properties);
        }
    }

    [Fact]
    public void ReaderRejectsADifferentRecordOverlappingASharedFormattingRecord()
    {
        var rich = new OcsWordStyle(Bold: true, Italic: true, HalfPoints: 24);
        var streams = Write(new([new([new("A", rich), new("B"), new("C", rich), new("D", new(Italic: true))])]));
        var index = TableEntry(streams.Word, streams.Table, 12);
        Assert.Equal(12, index.Length);
        var page = streams.Word.AsSpan(I32(index, 8) * 512, 512);
        var offsetsStart = (page[^1] + 1) * sizeof(int);
        var shared = page[offsetsStart];
        Assert.Equal(shared, page[offsetsStart + 2]);
        Assert.Equal(rich, Read(streams).Paragraphs[0].Runs[2].Style);

        // The high byte of sprmCFBold is a valid record length at a distinct even offset.
        Assert.Equal(8, page[shared * 2 + 2]);
        page[offsetsStart + 3] = (byte)(shared + 1);
        var error = Assert.Throws<InvalidDataException>(() => Read(streams));
        Assert.Contains("overlapping FKP property records", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void WritesOneParagraphMarkForAnEmptyStory()
    {
        var streams = Write(new([]));
        var (word, table) = (streams.Word, streams.Table);
        Assert.Equal(1, I32(word, 76));
        Assert.Equal("\r", Encoding.Unicode.GetString(word, I32(TableEntry(word, table, 33), 15), 2));
        Assert.Equal(0, I32(streams.Parids, 0));
        Assert.Equal(3, I32(streams.Parids, 4));
    }

    [Fact]
    public void PreservesCustomSectionGeometryAndSignedMargins()
    {
        var geometry = new OcsWordSection(Width: 16838, Height: 11906, Landscape: true,
            Top: -1337, Right: 1710, Bottom: -1610, Left: 1080, Header: 321, Footer: 432,
            Gutter: 543, ColumnSpace: 654, LinePitch: 18);
        var streams = Write(new([new([new("landscape")])]) { Section = geometry });
        Assert.Equal(geometry, ReadSection(streams.Word, streams.Table));
        Assert.Equal(geometry, Read(streams).Section);
    }

    [Fact]
    public void WritesParagraphMarkPositionsAndPreservesSuppliedIdentifiers()
    {
        OcsWordDocument document = new([
            new([new("🙂"), new("x")]) { TextId = 41 },
            new([]) { ParagraphId = 1 },
            new([new("xy")]) { ParagraphId = 0x7FFFFFFF, TextId = 0x7FFFFFFF },
            new([])
        ]) { DocumentId = 0x76543210 };
        var streams = Write(document);

        Assert.Equal(0x76543210, I32(streams.Dop, 674));
        Assert.Equal(11, I32(streams.Dop, 678));
        Assert.Equal(4 + 12 * document.Paragraphs.Length, streams.Parids.Length);
        Assert.Equal(
            [3, 4, 7, 8, 11, 2, 41, 1, 0x77777777, 0x7FFFFFFF, 0x7FFFFFFF, 3, 0x77777777],
            Enumerable.Range(0, streams.Parids.Length / 4).Select(i => I32(streams.Parids, i * 4)));
    }

    [Fact]
    public void DerivesTheSameDocumentIdAcrossRunBoundaries()
    {
        var first = Write(new([new([new("a"), new("🙂")]), new([new("b")])]));
        var sameText = Write(new([new([new("a🙂", new(Bold: true))]), new([new("b")])]));
        var otherParagraphs = Write(new([new([new("a🙂b")])]));

        var id = I32(first.Dop, 674);
        Assert.InRange(id, 1, int.MaxValue);
        Assert.Equal(id, I32(sameText.Dop, 674));
        Assert.NotEqual(id, I32(otherParagraphs.Dop, 674));
        Assert.Equal(first.Parids, sameText.Parids);
    }

    [Fact]
    public void WritesParidsAtTheStoryAndParagraphLimits()
    {
        var paragraphCount = OcsWordDocument.MaxParagraphs;
        var characterCount = OcsWordDocument.MaxCharacters;
        var paragraphSize = characterCount / paragraphCount;
        var paragraph = new OcsWordParagraph([new(new string('x', paragraphSize - 1))]);
        var paragraphs = Enumerable.Repeat(paragraph, paragraphCount).ToArray();
        var streams = Write(new(paragraphs));

        Assert.Equal(characterCount, I32(streams.Word, 76));
        Assert.Equal(4 + 12 * paragraphCount, streams.Parids.Length);
        Assert.Equal(paragraphSize - 1, I32(streams.Parids, 0));
        Assert.Equal(characterCount - 1, I32(streams.Parids, 4 * (paragraphCount - 1)));
        Assert.Equal(characterCount + 2, I32(streams.Parids, 4 * paragraphCount));
        Assert.Equal(1, I32(streams.Parids, 4 * (paragraphCount + 1)));
        Assert.Equal(paragraphCount, I32(streams.Parids, streams.Parids.Length - 8));

        AssertRejected(new([.. paragraphs, paragraph]));
        paragraphs[^1] = new([new(new string('x', paragraphSize))]);
        AssertRejected(new(paragraphs));
    }

    [Theory]
    [InlineData(0, 11)]
    [InlineData(11, 11)]
    [InlineData(12, 12)]
    [InlineData(14, 14)]
    [InlineData(15, 15)]
    public void WritesTheSelectedCompatibilityMode(int input, int output)
    {
        var written = Write(new([]) { Defaults = new(CompatibilityMode: input) });
        Assert.Equal(output, I32(written.Dop, 678));
    }

    [Fact]
    public void RejectsDuplicateAndOutOfRangeIdsBeforeWriting()
    {
        AssertRejected(new([]) { DocumentId = 0x80000000 });
        AssertRejected(new([new([]) { ParagraphId = 0x80000000 }]));
        AssertRejected(new([new([]) { TextId = 0x80000000 }]));
        AssertRejected(new([new([]) { ParagraphId = 1 }, new([]) { ParagraphId = 1 }]));
        AssertRejected(new([]) { Defaults = new(CompatibilityMode: 13) });
    }

    [Fact]
    public void AcceptsDiscardAsTheOutputForValidation()
    {
        OcsWordBinaryWriter.Write(new([new([new("valid")])]), OcsWordOutput.Discard, default);
        Assert.Throws<InvalidDataException>(() =>
            OcsWordBinaryWriter.Write(new([]) { DocumentId = uint.MaxValue }, OcsWordOutput.Discard, default));
    }

    [Fact]
    public void PreparedLayoutValidatesBeforeOpeningAndUsesTheOpenersCancellationToken()
    {
        Assert.Throws<InvalidDataException>(() =>
            OcsWordBinaryWriter.Prepare(new([]) { DocumentId = uint.MaxValue }, default));
        using var discovery = new CancellationTokenSource();
        var document = new OcsWordDocument([new([new("First")]), new([new("Second")])]);
        var write = OcsWordBinaryWriter.Prepare(document, discovery.Token);
        discovery.Cancel();

        using var body = new ForwardOnlyStream();
        using var table = new ForwardOnlyStream();
        var output = OcsWordOutput.Discard with { Body = body, Table = table };
        Assert.Throws<OperationCanceledException>(() => write(output, new CancellationToken(true)));
        Assert.Empty(body.Bytes);
        write(output, default);
        var expected = Write(document);
        Assert.Equal(expected.Word, body.Bytes);
        Assert.Equal(expected.Table, table.Bytes);
    }

    [Theory]
    [InlineData("Aptos", 0x0406)]
    [InlineData("Noto Sans 日本語", 0)]
    public void WritesDocumentDefaultsToNormalAndTheFontTable(string fontName, int language)
    {
        OcsWordDefaults defaults = new(FontName: fontName, HalfPoints: 24, SpaceBefore: 80, SpaceAfter: 160,
            Line: 278, KernHalfPoints: 4, Language: (ushort)language, CompatibilityMode: 15);
        var streams = Write(new([new([new("inherited baseline")])]) { Defaults = defaults });
        var (word, table) = (streams.Word, streams.Table);
        Assert.Equal(0x0147, U16(word, 2));
        Assert.Equal(0, U16(word, 6));
        Assert.Equal(694, streams.Dop.Length);
        Assert.Equal(15, I32(streams.Dop, 678));

        var fonts = streams.Fonts;
        Assert.Equal(1, U16(fonts, 0));
        Assert.Equal(fonts.Length, 5 + fonts[4]);
        Assert.Equal(0, fonts[5]); // Default pitch and unspecified family.
        Assert.Equal(1, fonts[8]); // DEFAULT_CHARSET.
        Assert.All(fonts[10..44], value => Assert.Equal(0, value));
        Assert.Equal(fontName + "\0", Encoding.Unicode.GetString(fonts.AsSpan(44)));

        var stylesheet = streams.Styles;
        var style = 2 + U16(stylesheet, 0);
        var styleLength = U16(stylesheet, style);
        var normalNameLength = U16(stylesheet, style + 12);
        var papxStart = style + 14 + (normalNameLength + 1) * 2;
        var papxLength = U16(stylesheet, papxStart);
        Assert.Equal(16, papxLength);
        var papx = stylesheet.AsSpan(papxStart + 2, papxLength);
        Assert.Equal(0, U16(papx, 0));
        Assert.Equal(0x6412, U16(papx, 2));
        Assert.Equal(defaults.Line, U16(papx, 4));
        Assert.Equal(1, U16(papx, 6));
        Assert.Equal(0xA413, U16(papx, 8));
        Assert.Equal(defaults.SpaceBefore, U16(papx, 10));
        Assert.Equal(0xA414, U16(papx, 12));
        Assert.Equal(defaults.SpaceAfter, U16(papx, 14));

        var chpxStart = papxStart + 2 + papxLength;
        var chpxLength = U16(stylesheet, chpxStart);
        Assert.Equal(style + 2 + styleLength, chpxStart + 2 + chpxLength);
        var chpx = stylesheet.AsSpan(chpxStart + 2, chpxLength);
        var expectedProperties = new List<(int Opcode, int Operand)>
        {
            (0x4A43, defaults.HalfPoints), (0x484B, defaults.KernHalfPoints),
            (0x4A4F, 0), (0x4A50, 0), (0x4A51, 0), (0x4A5E, 0), (0x4A61, defaults.HalfPoints)
        };
        if (language != 0)
        {
            expectedProperties.Add((0x486D, language));
            expectedProperties.Add((0x4873, language));
        }
        Assert.Equal(expectedProperties.Count * 4, chpx.Length);
        for (var i = 0; i < expectedProperties.Count; i++)
            Assert.Equal(expectedProperties[i], (U16(chpx, 4 * i), U16(chpx, 4 * i + 2)));

        var textOffset = I32(TableEntry(word, table, 33), 15);
        var storyLength = I32(word, 76) * 2;
        Assert.Empty(Assert.Single(ReadFormatting(word, table, textOffset, storyLength, paragraph: false)).Properties);
        Assert.Equal(new byte[] { 0, 0 },
            Assert.Single(ReadFormatting(word, table, textOffset, storyLength, paragraph: true)).Properties);
        Assert.Equal("inherited baseline", Assert.Single(Assert.Single(Read(streams, defaults).Paragraphs).Runs).Text);
    }

    [Theory]
    [InlineData("", 24, 160, 278, 2)]
    [InlineData("font\0name", 24, 160, 278, 2)]
    [InlineData("Aptos", 1639, 160, 278, 2)]
    [InlineData("Aptos", 24, 31681, 278, 2)]
    [InlineData("Aptos", 24, 160, 0, 2)]
    [InlineData("Aptos", 24, 160, 278, 1639)]
    public void RejectsUnsupportedDefaultStylesBeforeWriting(string fontName, int size, int after, int line, int kern)
    {
        OcsWordDocument document = new([])
        {
            Defaults = new(FontName: fontName, HalfPoints: size, SpaceAfter: after, Line: line, KernHalfPoints: kern)
        };
        AssertRejected(document);
    }

    [Theory]
    [InlineData("bad\nline", 20, 0u, 0)]
    [InlineData("bad\rline", 20, 0u, 0)]
    [InlineData("bad\0text", 20, 0u, 0)]
    [InlineData("a", 1, 0u, 0)]
    [InlineData("a", 1639, 0u, 0)]
    [InlineData("a", 20, 0x1000000u, 0)]
    [InlineData("a", 20, 0u, 4)]
    public void RejectsUnsupportedInputBeforeWriting(string text, int size, uint color, int alignment)
    {
        OcsWordDocument document = new([
            new([new(text, new(HalfPoints: size, ColorRgb: color))], Alignment: (OcsWordAlignment)alignment)
        ]);
        AssertRejected(document);
    }

    [Theory]
    [InlineData(143, 0, 360)]
    [InlineData(31681, 0, 360)]
    [InlineData(12240, -31666, 360)]
    [InlineData(12240, 31666, 360)]
    [InlineData(12240, 0, 0)]
    public void RejectsUnsupportedSectionGeometry(int width, int top, int linePitch)
    {
        OcsWordDocument document = new([]) { Section = new(Width: width, Top: top, LinePitch: linePitch) };
        AssertRejected(document);
    }

    [Fact]
    public void RejectsUnpairedSurrogatesAndOversizedRuns()
    {
        Assert.Throws<InvalidDataException>(() => Write(new([new([new("\uD800")])])));
        Assert.Throws<InvalidDataException>(() => Write(new([
            new([new(new string('x', OcsWordDocument.MaxRunCharacters + 1))])
        ])));
    }

    [Fact]
    public void ChecksTheEncodedStreamLimitBeforeWriting()
    {
        var rich = new OcsWordStyle(Bold: true, Italic: true, Underline: true, Strike: true, HalfPoints: 31);
        var runs = Enumerable.Range(0, OcsWordDocument.MaxRuns)
            .Select(i => new OcsWordRun("1234567", rich with { ColorRgb = (uint)i })).ToArray();
        AssertRejected(new([new(runs)]));
    }

    [Fact]
    public void ChecksCancellationBeforeWriting()
    {
        using var output = new ForwardOnlyStream();
        Assert.Throws<OperationCanceledException>(() =>
            OcsWordBinaryWriter.Write(new([]), new(output, output, output, output, output, output),
                new CancellationToken(canceled: true)));
        Assert.Empty(output.Bytes);
    }

    private static List<FormatRange> ReadFormatting(byte[] word, byte[] table, int start, int byteLength,
        bool paragraph)
    {
        var index = TableEntry(word, table, paragraph ? 13 : 12);
        var pageCount = (index.Length - 4) / 8;
        var ranges = new List<FormatRange>();
        Assert.Equal(start, I32(index, 0));
        Assert.Equal(start + byteLength, I32(index, pageCount * 4));
        for (var i = 0; i < pageCount; i++)
        {
            var pageOffset = I32(index, (pageCount + 1 + i) * 4) * 512;
            var page = word.AsSpan(pageOffset, 512);
            var entries = page[^1];
            Assert.InRange(entries, 1, paragraph ? 29 : 101);
            Assert.Equal(I32(index, i * 4), I32(page, 0));
            Assert.Equal(I32(index, (i + 1) * 4), I32(page, entries * 4));
            for (var j = 0; j < entries; j++)
            {
                var begin = I32(page, j * 4);
                var end = I32(page, (j + 1) * 4);
                Assert.True(begin < end);
                var indexStart = (entries + 1) * 4;
                var propertiesOffset = page[indexStart + j * (paragraph ? 13 : 1)] * 2;
                byte[] properties = [];
                if (propertiesOffset != 0)
                {
                    Assert.True(propertiesOffset >= indexStart + entries * (paragraph ? 13 : 1));
                    var length = page[propertiesOffset++];
                    if (paragraph)
                        length = length == 0 ? (byte)(2 * page[propertiesOffset++]) : (byte)(2 * length - 1);
                    properties = page.Slice(propertiesOffset, length).ToArray();
                }
                ranges.Add(new((begin - start) / 2, (end - start) / 2, properties));
            }
        }
        return ranges;
    }

    private static void AssertRejected(OcsWordDocument document)
    {
        using var output = new ForwardOnlyStream();
        Assert.Throws<InvalidDataException>(() =>
            OcsWordBinaryWriter.Write(document, new(output, output, output, output, output, output), default));
        Assert.Empty(output.Bytes);
    }

    private static WrittenWord Write(OcsWordDocument document)
    {
        using var word = new ForwardOnlyStream();
        using var table = new ForwardOnlyStream();
        using var styles = new ForwardOnlyStream();
        using var fonts = new ForwardOnlyStream();
        using var dop = new ForwardOnlyStream();
        using var parids = new ForwardOnlyStream();
        OcsWordBinaryWriter.Write(document, new(word, table, styles, fonts, dop, parids), default);
        return new(word.Bytes, table.Bytes, styles.Bytes, fonts.Bytes, dop.Bytes, parids.Bytes);
    }

    private static OcsWordDocument Read(WrittenWord parts, OcsWordDefaults? expected = null)
    {
        using var wordStream = new MemoryStream(parts.Word, writable: false);
        using var tableStream = new MemoryStream(parts.Table, writable: false);
        return OcsWordBinaryReader.Read(wordStream, tableStream, default, Open, expected);

        Stream? Open(string name) => name switch
        {
            "Stsh" => new MemoryStream(parts.Styles, writable: false),
            "Sttbfffn" => new MemoryStream(parts.Fonts, writable: false),
            "Dop" => new MemoryStream(parts.Dop, writable: false),
            "Parids" => new MemoryStream(parts.Parids, writable: false),
            _ => null
        };
    }

    private static OcsWordSection ReadSection(byte[] word, byte[] table)
    {
        var offset = I32(TableEntry(word, table, 6), 10);
        var end = offset + 2 + U16(word, offset);
        var sprms = new Dictionary<int, int>();
        for (var i = offset + 2; i < end;)
        {
            var opcode = U16(word, i);
            i += 2;
            if (opcode == 0x301D)
            {
                sprms.Add(opcode, word[i++]);
            }
            else
            {
                sprms.Add(opcode, U16(word, i));
                i += 2;
            }
        }
        Assert.Equal(12, sprms.Count);
        Assert.InRange(sprms[0x301D], 1, 2);
        return new(Width: sprms[0xB01F], Height: sprms[0xB020], Landscape: sprms[0x301D] == 2,
            Top: unchecked((short)sprms[0x9023]), Right: sprms[0xB022],
            Bottom: unchecked((short)sprms[0x9024]), Left: sprms[0xB021],
            Header: sprms[0xB017], Footer: sprms[0xB018], Gutter: sprms[0xB025],
            ColumnSpace: sprms[0x900C], LinePitch: sprms[0x9031]);
    }

    private static byte[] TableEntry(byte[] word, byte[] table, int pair)
    {
        var entry = 154 + pair * 8;
        return table.AsSpan(I32(word, entry), I32(word, entry + 4)).ToArray();
    }

    private static int I32(ReadOnlySpan<byte> bytes, int offset) =>
        BinaryPrimitives.ReadInt32LittleEndian(bytes[offset..]);

    private static int U16(ReadOnlySpan<byte> bytes, int offset) =>
        BinaryPrimitives.ReadUInt16LittleEndian(bytes[offset..]);

    private sealed record FormatRange(int Start, int End, byte[] Properties);

    private sealed record WrittenWord(byte[] Word, byte[] Table, byte[] Styles, byte[] Fonts, byte[] Dop, byte[] Parids);

    private sealed class ForwardOnlyStream(Action? onWrite = null) : Stream
    {
        private readonly MemoryStream _bytes = new();
        public byte[] Bytes => _bytes.ToArray();
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => Write(buffer.AsSpan(offset, count));
        public override void Write(ReadOnlySpan<byte> buffer)
        {
            _bytes.Write(buffer);
            onWrite?.Invoke();
        }
        protected override void Dispose(bool disposing)
        {
            if (disposing)
                _bytes.Dispose();
            base.Dispose(disposing);
        }
    }
}
