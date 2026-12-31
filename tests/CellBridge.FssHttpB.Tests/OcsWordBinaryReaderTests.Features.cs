using System.Buffers.Binary;
using System.Text;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.FssHttpB.Tests;

public sealed partial class OcsWordBinaryReaderTests
{
    [Theory]
    [InlineData(1)]
    [InlineData(6)]
    public void ClassifiesActualTextEffects(int effect) =>
        Assert.Throws<OcsWordUnsupportedFeatureException>(() => Read(Simple(chpx: [0x59, 0x28, (byte)effect])));

    [Theory]
    [InlineData(0)]
    [InlineData(7)]
    [InlineData(255)]
    public void RejectsAbsentOrInvalidTextEffects(int effect) =>
        Assert.Throws<InvalidDataException>(() => Read(Simple(chpx: [0x59, 0x28, (byte)effect])));

    [Fact]
    public void ReadsBoldRedFormattingWhenNoFontSubstitutionIsNeeded()
    {
        var document = Read(Simple(chpx: [0x35, 0x08, 1, 0x86, 0x2A, 0, 0x70, 0x68, 0xFF, 0, 0, 0]));
        var run = Assert.Single(Assert.Single(document.Paragraphs).Runs);
        Assert.Equal(new OcsWordStyle(Bold: true, ColorRgb: 0xFF0000), run.Style);
    }

    [Theory]
    [InlineData(0x01)]
    [InlineData(0x02)]
    [InlineData(0x04)]
    public void ClassifiesFontSubstitutionAsUnsupported(int fontFixup)
    {
        Assert.Throws<OcsWordUnsupportedFeatureException>(() => Read(Simple(chpx:
            [0x35, 0x08, 1, 0x86, 0x2A, (byte)fontFixup, 0x70, 0x68, 0xFF, 0, 0, 0])));
    }

    [Theory]
    [InlineData("862A03")] // FFM values are discrete.
    [InlineData("862AFF")]
    [InlineData("862A")] // Missing FFM operand.
    [InlineData("862A01350802")] // Invalid bold operand after a valid font fixup.
    public void RejectsMalformedFontFixupFormatting(string grpprl) =>
        Assert.Throws<InvalidDataException>(() => Read(Simple(chpx: Convert.FromHexString(grpprl))));

    [Fact]
    public void MalformedFormattingAndTextTakePrecedenceOverRecognizedEffects()
    {
        Assert.Throws<InvalidDataException>(() => Read(Simple(chpx: [0x59, 0x28])));
        Assert.Throws<InvalidDataException>(() => Read(Simple(chpx: [0x59, 0x28, 1, 0x35, 0x08, 2])));
        Assert.Throws<InvalidDataException>(() => Read(Simple(chpx: [0x59, 0x28, 1, 0x17, 0x68, 1, 0, 0, 0])));
        var streams = Simple(chpx: [0x59, 0x28, 1]);
        SetWord(streams.Word, TextStart, 0xD800);
        Assert.Throws<InvalidDataException>(() => Read(streams));
    }

    [Theory]
    [InlineData(3)]
    [InlineData(4)]
    public void AcceptsZeroPictureLocationOnlyOnSpecialSeparatorMarks(int mark)
    {
        byte[] separator = [0x03, 0x6A, 0, 0, 0, 0, 0x55, 0x08, 1];
        byte[] spacing = [0, 6, 0, 0, 0x12, 0x64, 0xF0, 0, 1, 0, 0x14, 0xA4, 0, 0];
        var streams = MakeBinary([(TextStart, $"X\r{(char)mark}\r\rH\r\r\r\r", false)],
            [(TextStart, TextStart + 4, []), (TextStart + 4, TextStart + 6, separator),
             (TextStart + 6, TextStart + 20, [])],
            [(TextStart, TextStart + 4, []), (TextStart + 4, TextStart + 8, spacing),
             (TextStart + 8, TextStart + 20, [])]);
        SetDword(streams.Word, 76, 2);
        SetDword(streams.Word, 84, 7);
        SetDword(streams.Table, SectionTable + 4, 10);
        var headers = new byte[56];
        for (int i = 1; i <= 12; i++)
            SetDword(headers, i * 4, i < 8 ? 3 : 6);
        streams = AppendTable(streams, 11, headers);
        Assert.Throws<OcsWordUnsupportedFeatureException>(() => Read(streams));
        SetWord(streams.Word, TextStart + 4, 'X');
        Assert.Throws<InvalidDataException>(() => Read(streams));
        Assert.Throws<InvalidDataException>(() => Read(Simple(chpx: separator)));
        Assert.Throws<InvalidDataException>(() => Read(Simple(chpx: separator[..6])));
        separator[2] = 1;
        Assert.Throws<InvalidDataException>(() => Read(Simple(chpx: separator)));
    }

    [Fact]
    public void ClassifiesHeaderTextAfterValidatingTheNativeIdentityAndStructure()
    {
        var streams = MakeBinary([(TextStart, "X\rHeader\r\r\r\r", false)],
            [(TextStart, TextStart + 24, [])], [(TextStart, TextStart + 24, [])]);
        SetDword(streams.Word, 76, 2);
        SetDword(streams.Word, 84, 9);
        SetDword(streams.Table, SectionTable + 4, 12);
        var table = new byte[56];
        for (int i = 8; i <= 12; i++)
            SetDword(table, i * 4, 8);
        streams = AppendTable(streams, 11, table);

        using var word = new MemoryStream(streams.Word, writable: false);
        using var oneTable = new MemoryStream(streams.Table, writable: false);
        OcsWordDocument ReadNative(uint id) =>
            OcsWordBinaryReader.Read(word, oneTable, default, OpenTestExternal, new(), id);

        Assert.Throws<OcsWordUnsupportedFeatureException>(() => ReadNative(TestDocumentId));
        Assert.Throws<InvalidDataException>(() => ReadNative(TestDocumentId + 1));
        SetDword(streams.Table, streams.Table.Length - 8, 7);
        Assert.Throws<InvalidDataException>(() => ReadNative(TestDocumentId));
        SetDword(streams.Table, streams.Table.Length - 8, 8);
        SetWord(streams.Word, TextStart + 4, 0xD800);
        Assert.Throws<InvalidDataException>(() => ReadNative(TestDocumentId));
        SetWord(streams.Word, TextStart + 4, 'H');
        streams.Word[CharacterPage + 511] = 0;
        Assert.Throws<InvalidDataException>(() => ReadNative(TestDocumentId));
    }

    [Fact]
    public void ClassifiesFieldsOnlyWhenMarkersFormattingAndInstructionsAgree()
    {
        byte[] special = [0x55, 0x08, 1];
        var streams = MakeBinary([(TextStart, "\u0013PAGE\u0015\r", false)],
            [(TextStart, TextStart + 2, special), (TextStart + 2, TextStart + 10, []),
             (TextStart + 10, TextStart + 12, special), (TextStart + 12, TextStart + 14, [])],
            [(TextStart, TextStart + 14, [])]);
        byte[] fields = [0, 0, 0, 0, 5, 0, 0, 0, 7, 0, 0, 0, 0x13, 0x21, 0x15, 0];
        streams = AppendTable(streams, 16, fields);

        Assert.Throws<OcsWordUnsupportedFeatureException>(() => ReadWithParids(streams, 6));
        streams.Table[^3] = 0x2E; // DDEAUTO.
        Assert.Throws<InvalidDataException>(() => ReadWithParids(streams, 6));
        streams.Table[^3] = 0x21;
        SetWord(streams.Word, TextStart + 2, 'Z');
        Assert.Throws<InvalidDataException>(() => ReadWithParids(streams, 6));
    }

    [Fact]
    public void ClassifiesMultipleSectionsOnlyWhenSectionBoundariesMatchTheStory()
    {
        var streams = MakeBinary([(TextStart, "X\fY\r", false)],
            [(TextStart, TextStart + 8, [])],
            [(TextStart, TextStart + 4, []), (TextStart + 4, TextStart + 8, [])]);
        var sections = new byte[36];
        SetDword(sections, 4, 2);
        SetDword(sections, 8, 6);
        SetDword(sections, 14, -1);
        SetDword(sections, 26, -1);
        streams = AppendTable(streams, 6, sections);

        Assert.Throws<OcsWordUnsupportedFeatureException>(() => ReadWithParids(streams, 1, 3));
        SetWord(streams.Word, TextStart + 2, '\r');
        Assert.Throws<InvalidDataException>(() => ReadWithParids(streams, 1, 3));
    }

    [Fact]
    public void ClassifiesNonNormalStylesWithAParagraphStyleInTheCatalog()
    {
        var streams = Simple(papx: [0, 1, 1, 0]);
        var styles = RequiredNativeMetadata["Stsh"].Bytes;
        int normal = 2 + BinaryPrimitives.ReadUInt16LittleEndian(styles);
        int next = normal + 2 + BinaryPrimitives.ReadUInt16LittleEndian(styles.AsSpan(normal));
        const string headingName = "Heading 1";
        const int nameLengthOffset = 12;
        int normalProperties = normal + nameLengthOffset + 2 * ("Normal".Length + 2);
        byte[] heading =
        [
            .. styles.AsSpan(normal, nameLengthOffset), 0, 0,
            .. Encoding.Unicode.GetBytes(headingName), 0, 0,
            .. styles.AsSpan(normalProperties, next - normalProperties)
        ];
        SetWord(heading, 0, heading.Length - 2);
        SetWord(heading, 2, 1); // stiHeading1.
        SetWord(heading, 4, 1); // Paragraph style based on Normal.
        SetWord(heading, 8, heading.Length - 2);
        SetWord(heading, nameLengthOffset, headingName.Length);
        SetWord(heading, nameLengthOffset + 2 * (headingName.Length + 3), 1); // The UPX names the heading's style index.
        byte[] withHeading = [.. styles.AsSpan(0, next), .. heading, .. styles.AsSpan(next + 2)];

        Assert.Throws<OcsWordUnsupportedFeatureException>(() =>
            ReadWithOverride(streams, "Stsh", 1, withHeading, new()));
        Assert.Throws<InvalidDataException>(() =>
            ReadWithOverride(streams, "Stsh", 1, styles, new()));
        SetWord(withHeading, next + 14, 0xD800);
        Assert.Throws<InvalidDataException>(() =>
            ReadWithOverride(streams, "Stsh", 1, withHeading, new()));
    }

    [Fact]
    public void ClassifiesTableMarksWithAConsistentRowBoundary()
    {
        var streams = MakeBinary([(TextStart, "X\a\a\r", false)],
            [(TextStart, TextStart + 8, [])],
            [(TextStart, TextStart + 4, [3, 0, 0, 0x16, 0x24, 1]),
             (TextStart + 4, TextStart + 6, [0, 4, 0, 0, 0x16, 0x24, 1, 0x17, 0x24, 1]),
             (TextStart + 6, TextStart + 8, [])]);

        Assert.Throws<OcsWordUnsupportedFeatureException>(() => ReadWithParids(streams, 1, 2, 3));
        SetWord(streams.Word, TextStart + 2, '\r');
        Assert.Throws<InvalidDataException>(() => ReadWithParids(streams, 1, 2, 3));
    }

    [Fact]
    public void ValidatesNativeListMetadataAndWidePropertyLengthsBeforeHandingOff()
    {
        var streams = Simple(papx: [0, 3, 0, 0, 0x0B, 0x46, 1, 0]);
        var styles = RequiredNativeMetadata["Stsh"].Bytes;
        int normal = 2 + BinaryPrimitives.ReadUInt16LittleEndian(styles);
        int next = normal + 2 + BinaryPrimitives.ReadUInt16LittleEndian(styles.AsSpan(normal));
        byte[] listStyle = [0, 0, 107, 0, 0xF4, 0xFF, 1, 0, 0, 0, 0, 0,
            7, 0, .. Encoding.Unicode.GetBytes("No List"), 0, 0, 0, 0];
        SetWord(listStyle, 0, listStyle.Length - 2);
        SetWord(listStyle, 8, listStyle.Length - 2);
        byte[] withList = [.. styles.AsSpan(0, next), .. listStyle, .. styles.AsSpan(next + 2)];
        // The FIB length includes PlfLst and excludes the appended LVL.
        var definitions = new byte[30 + 36 + 4 + 4];
        SetWord(definitions, 0, 1);
        SetDword(definitions, 2, 43);
        definitions[28] = 1;
        SetDword(definitions, 30 + 28, 4);
        SetWord(definitions, 30 + 36, 0x840F);
        SetWord(definitions, definitions.Length - 4, 1);
        SetWord(definitions, definitions.Length - 2, 0x2022);
        var overrides = new byte[24];
        SetDword(overrides, 0, 1);
        SetDword(overrides, 4, 43);
        SetDword(overrides, 20, -1);
        int start = streams.Table.Length;
        SetPair(streams.Word, 73, start, 30);
        streams = (streams.Word, [.. streams.Table, .. definitions]);
        streams = AppendTable(streams, 74, overrides);
        streams = AppendTable(streams, 91, [0xFF, 0xFF, 1, 0, 0, 0, 0, 0]);
        streams = AppendTable(streams, 96, [0xFF, 0xFF, 1, 0, 0, 0, 0, 0]);
        streams = AppendTable(streams, 99, [16, 0, 0, 0, 6, 0, 0, 0, 1, 0, 0, 0, 0, 0, 1, 0]);

        using var prior = new MemoryStream(styles, writable: false);
        OcsWordDocument ReadList() => ReadWithOverride(streams, "Stsh", 1, withList, new(), prior);
        Assert.Throws<OcsWordUnsupportedFeatureException>(ReadList);
        Assert.Throws<InvalidDataException>(() =>
            ReadWithOverride(Simple(), "Stsh", 1, withList, new(), prior));
        Assert.True(prior.CanRead);
        streams.Table[^2] = 0; // Normal is a paragraph style, not a list style.
        Assert.Throws<InvalidDataException>(ReadList);
        streams.Table[^2] = 1;
        streams.Table[^12] = 0; // A frameset record cannot identify a list.
        Assert.Throws<InvalidDataException>(ReadList);
        streams.Table[^12] = 6;
        SetDword(streams.Table, start + definitions.Length + 4, 44);
        Assert.Contains("invalid or unrecognized list override", Assert.Throws<InvalidDataException>(ReadList).Message);
        SetDword(streams.Table, start + definitions.Length + 4, 43);
        SetDword(streams.Table, start + 30 + 28, -1);
        Assert.Throws<InvalidDataException>(ReadList);
    }

    private static (byte[] Word, byte[] Table) AppendTable((byte[] Word, byte[] Table) streams,
        int slot, byte[] contents)
    {
        SetPair(streams.Word, slot, streams.Table.Length, contents.Length);
        return (streams.Word, [.. streams.Table, .. contents]);
    }
}
