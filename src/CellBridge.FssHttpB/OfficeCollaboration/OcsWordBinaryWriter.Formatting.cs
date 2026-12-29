using System.Buffers.Binary;

namespace CellBridge.FssHttpB.OfficeCollaboration;

internal static partial class OcsWordBinaryWriter
{
    private static void WriteChpxPages(OcsWordParagraph[] paragraphs, FontCatalog fonts, List<int>? ends, Stream? output,
        CancellationToken ct)
    {
        var page = new FormattingPage(paragraphProperties: false, ends, output);
        Span<byte> chpx = stackalloc byte[33 + 4 * 4 + 3]; // Base CHPX, four font indexes and a hint.
        var offset = TextOffset;
        var start = offset;
        OcsWordStyle style = default;

        foreach (var paragraph in paragraphs)
        {
            ct.ThrowIfCancellationRequested();
            foreach (var run in paragraph.Runs)
            {
                if (run.Text.Length != 0)
                    AppendCharacterRange(page, chpx, fonts, run.Style, run.Text.Length, ref style, ref start, ref offset);
            }

            AppendCharacterRange(page, chpx, fonts, paragraph.Mark, 1, ref style, ref start, ref offset);
        }

        page.Add(start, offset, chpx[..EncodeCharacterProperties(chpx, style, fonts)]);
        page.Flush();
    }

    private static void AppendCharacterRange(FormattingPage page, Span<byte> chpx, FontCatalog fonts, OcsWordStyle nextStyle,
        int characters, ref OcsWordStyle style, ref int start, ref int offset)
    {
        if (style != nextStyle)
        {
            if (start < offset)
                page.Add(start, offset, chpx[..EncodeCharacterProperties(chpx, style, fonts)]);
            start = offset;
            style = nextStyle;
        }

        offset += characters * sizeof(char);
    }

    private static int EncodeCharacterProperties(Span<byte> chpx, OcsWordStyle style, FontCatalog fonts)
    {
        // CHPX consists of a byte length followed by a group of Prls.
        // Encode both normal and complex-script bold, italic and font size.
        if (style == default)
            return 0;
        var i = 1;
        if (style.Bold)
            i = WriteByteProperty(chpx, i, 0x0835, 1); // sprmCFBold
        if (style.Italic)
            i = WriteByteProperty(chpx, i, 0x0836, 1); // sprmCFItalic
        if (style.Strike)
            i = WriteByteProperty(chpx, i, 0x0837, 1); // sprmCFStrike
        if (style.Underline)
            i = WriteByteProperty(chpx, i, 0x2A3E, 1); // sprmCKul, single line
        if (style.HalfPoints is int size)
            i = WriteShortProperty(chpx, i, 0x4A43, size); // sprmCHps
        if (style.Fonts?.Ascii is { } ascii)
            i = WriteShortProperty(chpx, i, 0x4A4F, fonts.GetIndex(ascii)); // sprmCRgFtc0
        if (style.Fonts?.EastAsia is { } eastAsia)
            i = WriteShortProperty(chpx, i, 0x4A50, fonts.GetIndex(eastAsia)); // sprmCRgFtc1
        if (style.Fonts?.HighAnsi is { } highAnsi)
            i = WriteShortProperty(chpx, i, 0x4A51, fonts.GetIndex(highAnsi)); // sprmCRgFtc2
        if (style.Bold)
            i = WriteByteProperty(chpx, i, 0x085C, 1); // sprmCFBoldBi
        if (style.Italic)
            i = WriteByteProperty(chpx, i, 0x085D, 1); // sprmCFItalicBi
        if (style.Fonts?.ComplexScript is { } complexScript)
            i = WriteShortProperty(chpx, i, 0x4A5E, fonts.GetIndex(complexScript)); // sprmCFtcBi
        if (style.HalfPoints is int complexSize)
            i = WriteShortProperty(chpx, i, 0x4A61, complexSize); // sprmCHpsBi
        if (style.Fonts is { Hint: not OcsWordFontHint.Default } fontOverride)
            i = WriteByteProperty(chpx, i, 0x286F, (byte)fontOverride.Hint); // sprmCIdctHint
        if (style.ColorRgb is uint color)
        {
            PutUInt16(chpx, i, 0x6870); // sprmCCv, COLORREF is R, G, B, fAuto.
            chpx[i + 2] = (byte)(color >> 16);
            chpx[i + 3] = (byte)(color >> 8);
            chpx[i + 4] = (byte)color;
            chpx[i + 5] = 0;
            i += 6;
        }
        chpx[0] = (byte)(i - 1);
        return i == 1 ? 0 : i;
    }

    private static void WritePapxPages(OcsWordParagraph[] paragraphs, List<int>? ends, Stream? output,
        CancellationToken ct)
    {
        var page = new FormattingPage(paragraphProperties: true, ends, output);
        Span<byte> papx = stackalloc byte[6];
        var offset = TextOffset;
        foreach (var paragraph in paragraphs)
        {
            ct.ThrowIfCancellationRequested();
            var start = offset;
            foreach (var run in paragraph.Runs)
                offset += run.Text.Length * sizeof(char);
            offset += sizeof(char);
            page.Add(start, offset, papx[..EncodeParagraphProperties(papx, paragraph.Alignment)]);
        }
        page.Flush();
    }

    private static int EncodeParagraphProperties(Span<byte> papx, OcsWordAlignment alignment)
    {
        // PapxInFkp has two length encodings. For the even-length default
        // GrpPrlAndIstd, use cb=0 and cb'=1 to encode a two-byte Normal istd.
        if (alignment == OcsWordAlignment.Left)
        {
            papx[0] = 0;
            papx[1] = 1;
            PutUInt16(papx, 2, 0);
            return 4;
        }

        // 2 * cb - 1 bytes follow cb: the Normal istd and one alignment Prl.
        papx[0] = 3;
        PutUInt16(papx, 1, 0);
        return WriteByteProperty(papx, 3, 0x2461, (byte)alignment); // sprmPJc
    }

    private static int WriteByteProperty(Span<byte> buffer, int offset, int sprm, byte operand)
    {
        PutUInt16(buffer, offset, sprm);
        buffer[offset + 2] = operand;
        return offset + 3;
    }

    private static int WriteShortProperty(Span<byte> buffer, int offset, int sprm, int operand)
    {
        PutUInt16(buffer, offset, sprm);
        PutUInt16(buffer, offset + 2, operand);
        return offset + 4;
    }

    private sealed class FormattingPage(bool paragraphProperties, List<int>? ends, Stream? output)
    {
        // FKP page layout: rgfc offsets, one byte or one BxPap per range,
        // Chpx/PapxInFkp records at even byte offsets, and a final range count.
        private readonly byte[] _page = new byte[PageSize];
        private readonly int[] _starts = new int[paragraphProperties ? 29 : 101];
        private readonly byte[] _propertyOffsets = new byte[paragraphProperties ? 29 : 101];
        private readonly byte[] _propertyLengths = new byte[paragraphProperties ? 29 : 101];
        private readonly int _indexSize = paragraphProperties ? 13 : 1;
        private int _propertyStart = PageSize - 1;
        private int _count;
        private int _end;

        internal void Add(int start, int end, ReadOnlySpan<byte> properties)
        {
            var existing = FindProperties(properties);
            var propertyStart = existing >= 0 ? _propertyStart : (_propertyStart - properties.Length) & ~1;
            if (_count == _starts.Length || (_count + 2) * sizeof(int) + (_count + 1) * _indexSize > propertyStart)
            {
                Flush();
                existing = properties.IsEmpty ? 0 : -1;
                propertyStart = (_propertyStart - properties.Length) & ~1;
            }

            if (existing < 0)
            {
                properties.CopyTo(_page.AsSpan(propertyStart));
                _propertyStart = propertyStart;
                existing = propertyStart / 2;
            }

            _starts[_count] = start;
            _propertyOffsets[_count] = (byte)existing;
            _propertyLengths[_count] = (byte)properties.Length;
            _count++;
            _end = end;
        }

        private int FindProperties(ReadOnlySpan<byte> properties)
        {
            if (properties.IsEmpty)
                return 0; // No direct character properties.

            for (var i = 0; i < _count; i++)
            {
                var existing = _propertyOffsets[i];
                if (_propertyLengths[i] == properties.Length &&
                    properties.SequenceEqual(_page.AsSpan(existing * 2, properties.Length)))
                    return existing;
            }
            return -1;
        }

        internal void Flush()
        {
            ends?.Add(_end);
            if (output is not null)
            {
                var indexStart = (_count + 1) * sizeof(int);
                for (var i = 0; i < _count; i++)
                {
                    PutInt32(_page, i * sizeof(int), _starts[i]);
                    _page[indexStart + i * _indexSize] = _propertyOffsets[i];
                }
                PutInt32(_page, _count * sizeof(int), _end);
                _page[^1] = (byte)_count;
                output.Write(_page);
            }

            Array.Clear(_page);
            _propertyStart = _page.Length - 1;
            _count = 0;
        }
    }

    private static void PutUInt16(Span<byte> bytes, int offset, int value) =>
        BinaryPrimitives.WriteUInt16LittleEndian(bytes[offset..], (ushort)value);

    private static void PutInt32(Span<byte> bytes, int offset, int value) =>
        BinaryPrimitives.WriteInt32LittleEndian(bytes[offset..], value);
}
