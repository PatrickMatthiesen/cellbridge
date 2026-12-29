namespace CellBridge.FssHttpB.OfficeCollaboration;

internal static partial class OcsWordBinaryWriter
{
    private const int NativeWordVersion = 0x0147;
    private const int FibPairCount = 200;
    private const int FibExtensionOffset = 154 + 8 * FibPairCount;
    private const int SectionLength = 2 + 3 + 11 * 4; // Length, orientation Prl, and 11 word-operand Prls.
    private const int SectionIndexLength = 20;
    private const int PieceTableLength = 25;
    private const int DocumentPropertiesLength = 694;
    private const int AssociatedStringCount = 18;
    private const int AssociatedStringsLength = 6 + AssociatedStringCount * 2;

    private static void WriteFib(Stream output, int wordLength, int textEnd, int characters, TableLayout table,
        OcsWordDefaults defaults, int paragraphCount, int fontTableLength)
    {
        Span<byte> fib = stackalloc byte[TextOffset];
        fib.Clear();
        PutUInt16(fib, 0, 0xA5EC); // FibBase.wIdent
        PutUInt16(fib, 2, NativeWordVersion); // FibBase.nFib
        // The writer has no Office installation language. The text language belongs in Normal.
        PutUInt16(fib, 10, 0x1200); // fWhichTblStm (1Table) and fExtChar
        PutUInt16(fib, 12, 0x0135); // FibBase.nFibBack
        PutInt32(fib, 24, TextOffset);
        PutInt32(fib, 28, textEnd);
        PutUInt16(fib, 32, 14); // csw: FibRgW97 contains 14 words.
        PutUInt16(fib, 62, 22); // cslw: FibRgLw97 contains 22 double words.
        PutInt32(fib, 64, wordLength); // FibRgLw97.cbMac
        PutInt32(fib, 76, characters); // FibRgLw97.ccpText, in UTF-16 code units
        PutUInt16(fib, 152, FibPairCount);
        PutUInt16(fib, FibExtensionOffset, 5); // cswNew
        PutUInt16(fib, FibExtensionOffset + 2, NativeWordVersion); // nFibNew
        // Offsets are zero for OCSB2's external streams.
        var stylesheetLength = StylesheetLength(defaults);
        PutFibPair(fib, 0, 0, stylesheetLength); // StshfOrig
        PutFibPair(fib, 1, 0, stylesheetLength); // Stshf
        PutFibPair(fib, 6, 0, SectionIndexLength);
        PutFibPair(fib, 12, table.ChpxIndex, table.PapxIndex - table.ChpxIndex);
        PutFibPair(fib, 13, table.PapxIndex, table.AssociatedStrings - table.PapxIndex);
        PutFibPair(fib, 15, 0, fontTableLength);
        PutFibPair(fib, 31, 0, DocumentPropertiesLength);
        PutFibPair(fib, 32, table.AssociatedStrings, AssociatedStringsLength);
        PutFibPair(fib, 33, table.PieceTable, PieceTableLength);
        PutFibPair(fib, 183, 0, ParagraphIdsLength(paragraphCount));
        output.Write(fib);
    }

    private static void PutFibPair(Span<byte> fib, int index, int offset, int length)
    {
        var pairOffset = 154 + index * 8;
        PutInt32(fib, pairOffset, offset);
        PutInt32(fib, pairOffset + 4, length);
    }

    private static void ValidateSection(OcsWordSection section)
    {
        if (section is null)
            throw new InvalidDataException("The Word section is missing.");
        if (section.Width is < 144 or > 31680 || section.Height is < 144 or > 31680 ||
            section.Top is < -31665 or > 31665 || section.Bottom is < -31665 or > 31665 ||
            section.Left is < 0 or > 31680 || section.Right is < 0 or > 31680 ||
            section.Header is < 0 or > 31680 || section.Footer is < 0 or > 31680 ||
            section.Gutter is < 0 or > 31680 || section.ColumnSpace is < 0 or > 31680 ||
            section.LinePitch is < 1 or > 31680)
            throw new InvalidDataException("The Word section dimensions or margins are out of range.");
    }

    private static void WriteSection(Stream output, OcsWordSection section)
    {
        Span<byte> sepx = stackalloc byte[SectionLength];
        var i = WriteShortProperty(sepx, 2, 0x900C, section.ColumnSpace); // sprmSDxaColumns
        i = WriteShortProperty(sepx, i, 0xB017, section.Header); // sprmSDyaHdrTop
        i = WriteShortProperty(sepx, i, 0xB018, section.Footer); // sprmSDyaHdrBottom
        i = WriteByteProperty(sepx, i, 0x301D, section.Landscape ? (byte)2 : (byte)1); // sprmSBOrientation
        i = WriteShortProperty(sepx, i, 0xB01F, section.Width); // sprmSXaPage
        i = WriteShortProperty(sepx, i, 0xB020, section.Height); // sprmSYaPage
        i = WriteShortProperty(sepx, i, 0xB021, section.Left); // sprmSDxaLeft
        i = WriteShortProperty(sepx, i, 0xB022, section.Right); // sprmSDxaRight
        // Negative top/bottom margins are stored as signed 16-bit twip distances.
        i = WriteShortProperty(sepx, i, 0x9023, unchecked((ushort)section.Top)); // sprmSDyaTop
        i = WriteShortProperty(sepx, i, 0x9024, unchecked((ushort)section.Bottom)); // sprmSDyaBottom
        i = WriteShortProperty(sepx, i, 0xB025, section.Gutter); // sprmSDzaGutter
        i = WriteShortProperty(sepx, i, 0x9031, section.LinePitch); // sprmSDyaLinePitch
        PutUInt16(sepx, 0, i - 2);
        output.Write(sepx);
    }

    private static void WriteTable(BinaryWriter writer, int characters, int sectionOffset,
        List<int> chpxEnds, int firstChpxPage, List<int> papxEnds, int firstPapxPage)
    {
        WriteSectionIndex(writer, characters, sectionOffset);
        WriteFormattingIndex(writer, chpxEnds, firstChpxPage);
        WriteFormattingIndex(writer, papxEnds, firstPapxPage);
        writer.Write(ushort.MaxValue); // SttbfAssoc.fExtend
        writer.Write((ushort)AssociatedStringCount);
        writer.Write((ushort)0); // cbExtra
        WriteZeros(writer.BaseStream, AssociatedStringCount * sizeof(ushort)); // Empty strings.
        WritePieceTable(writer, characters);
    }

    private static void WriteSectionIndex(BinaryWriter writer, int characters, int sectionOffset)
    {
        writer.Write(0); // Beginning CP for the only section in PlcfSed.
        writer.Write(characters);
        writer.Write((ushort)0); // Sed.fn
        writer.Write(sectionOffset);
        writer.Write((ushort)0); // Sed.fnMpr
        writer.Write(-1); // Sed.fcMpr
    }

    private static void WriteFormattingIndex(BinaryWriter writer, List<int> ends, int firstPage)
    {
        writer.Write(TextOffset);
        foreach (var end in ends)
            writer.Write(end);
        for (var i = 0; i < ends.Count; i++)
            writer.Write(firstPage + i);
    }

    private static void WriteExternalParts(OcsWordOutput output, OcsWordDefaults defaults, FontCatalog fontCatalog,
        uint documentId, OcsWordParagraph[] paragraphs, HashSet<uint> reservedIds, CancellationToken ct)
    {
        using var styles = new BinaryWriter(output.Styles, Utf16, leaveOpen: true);
        using var fonts = new BinaryWriter(output.Fonts, Utf16, leaveOpen: true);
        using var ids = new BinaryWriter(output.Paragraphs, Utf16, leaveOpen: true);
        WriteStylesheet(styles, defaults);
        fontCatalog.Write(fonts, ct);
        WriteDocumentProperties(output.DocumentProperties, documentId, defaults.CompatibilityMode);
        WriteParagraphIds(ids, paragraphs, reservedIds, ct);
    }

    private static void WriteDocumentProperties(Stream output, uint documentId, int compatibilityMode)
    {
        Span<byte> dop = stackalloc byte[DocumentPropertiesLength];
        dop.Clear();
        PutUInt16(dop, 0, 0x20); // Footnotes at the bottom of the page.
        PutUInt16(dop, 2, 4); // Footnote numbering starts at one (nFtn).
        PutUInt16(dop, 10, 720); // Default tab stops every half inch (dxaTab).
        PutUInt16(dop, 52, 4); // Endnote numbering starts at one (nEdn).
        PutUInt16(dop, 54, 3); // Endnotes at the end of the document (epc).
        // These offsets follow Word's OCSB2 Dop layout.
        PutInt32(dop, 674, (int)documentId);
        PutInt32(dop, 678, compatibilityMode == 0 ? 11 : compatibilityMode);
        PutInt32(dop, 686, 220); // Default image resolution, dots per inch.
        PutInt32(dop, 690, 1); // fChartTrackingRefBased
        output.Write(dop);
    }

    private static void WritePieceTable(BinaryWriter writer, int characters)
    {
        writer.Write((byte)2); // Clx.clxt: Pcdt, with no preceding Prc records.
        writer.Write(20); // PlcPcd length: two CPs, one Pcd, and the OCSB2 trailer.
        writer.Write(0);
        writer.Write(characters);
        writer.Write((ushort)0); // This piece contains paragraph marks.
        writer.Write(TextOffset); // FcCompressed.fc with fCompressed clear (UTF-16).
        writer.Write((ushort)0); // Prm0: no property overrides.
        writer.Write(0); // The native one-piece Clx requires a trailing dword.
    }

    private readonly record struct TableLayout(int ChpxPages, int PapxPages)
    {
        internal int ChpxIndex => SectionIndexLength;
        internal int PapxIndex => ChpxIndex + sizeof(int) + ChpxPages * 8;
        internal int AssociatedStrings => PapxIndex + sizeof(int) + PapxPages * 8;
        internal int PieceTable => AssociatedStrings + AssociatedStringsLength;
        internal int End => PieceTable + PieceTableLength;
    }
}
