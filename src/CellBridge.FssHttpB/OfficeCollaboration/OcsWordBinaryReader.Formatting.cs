namespace CellBridge.FssHttpB.OfficeCollaboration;

internal static partial class OcsWordBinaryReader
{
    private static List<FormatRange> ReadFormattingPages(Stream word, Stream table, Fib fib,
        Extent index, bool[] occupiedPages, StyleFont[] fonts, byte[] styleKinds, ContentFeatures features,
        bool paragraph, CancellationToken ct)
    {
        if (index.Length < 12 || (index.Length - 4) % 8 != 0)
            throw Invalid("invalid formatting page index length");

        // A PLC stores its FC boundaries first, then its page numbers.
        int count = (index.Length - 4) / 8;
        if (count > occupiedPages.Length)
            throw Invalid("too many formatting pages");
        int entryStart = index.Start + (count + 1) * 4;
        var ranges = new List<FormatRange>();
        Span<byte> page = stackalloc byte[PageSize];
        uint start = ReadDword(table, index.Start, index.End);
        for (int i = 0; i < count; i++)
        {
            ct.ThrowIfCancellationRequested();
            uint end = ReadDword(table, index.Start + (i + 1) * 4, index.End);
            uint pageNumber = ReadDword(table, entryStart + i * 4, index.End) & 0x003FFFFF;
            if (start >= end || start < fib.HeaderLength || end > fib.WordLength ||
                pageNumber >= fib.WordLength / PageSize || pageNumber * PageSize < fib.HeaderLength ||
                occupiedPages[(int)pageNumber])
                throw Invalid("invalid or reused formatting page");

            occupiedPages[(int)pageNumber] = true;
            ReadAt(word, (int)pageNumber * PageSize, page, fib.WordLength);
            ReadFormattingPage(page, (int)start, (int)end, fonts, styleKinds, features, paragraph, ranges);
            start = end;
        }
        return ranges;
    }

    private static void ReadFormattingPage(ReadOnlySpan<byte> page, int start, int end,
        StyleFont[] fonts, byte[] styleKinds, ContentFeatures features, bool paragraph, List<FormatRange> ranges)
    {
        int count = page[^1];
        int offsetsEnd = (count + 1) * 4;
        int recordIndexStride = paragraph ? 13 : 1;
        int indexEnd = offsetsEnd + count * recordIndexStride;
        // Character FKP entries also include paragraph marks and metadata
        // splits, neither of which necessarily emits an output run.
        int rangeLimit = paragraph
            ? OcsWordDocument.MaxParagraphs
            : OcsWordDocument.MaxRuns + 2 * OcsWordDocument.MaxParagraphs;
        if (count == 0 || count > (paragraph ? 29 : 101) || indexEnd >= page.Length - 1 ||
            count > rangeLimit - ranges.Count || U32(page, 0) != start || U32(page, count * 4) != end)
            throw Invalid("invalid FKP range table");

        Span<bool> occupied = stackalloc bool[PageSize - 1];
        Span<byte> recordRanges = stackalloc byte[PageSize / 2];
        occupied.Clear();
        recordRanges.Clear();
        int firstRange = ranges.Count;
        for (int i = 0; i < count; i++)
        {
            uint next = U32(page, (i + 1) * 4);
            if (next <= start || next > end)
                throw Invalid("unsorted FKP range");

            int recordIndex = page[offsetsEnd + i * recordIndexStride];
            int offset = recordIndex * 2;
            var style = default(OcsWordStyle);
            var alignment = OcsWordAlignment.Left;
            bool special = false;
            bool separator = false;
            bool inTable = false;
            bool tableRowMark = false;
            if (offset != 0)
            {
                if (offset < indexEnd || offset >= page.Length - 1)
                    throw Invalid("formatting record overlaps its FKP range table");

                // A shared record has already been checked and decoded for this page.
                int previous = recordRanges[recordIndex];
                if (previous != 0)
                {
                    var format = ranges[firstRange + previous - 1];
                    ranges.Add(format with { Start = start, End = (int)next });
                    start = (int)next;
                    continue;
                }

                int prefix = 1;
                int length = page[offset];
                if (paragraph && length == 0)
                {
                    if (offset + 1 >= page.Length - 1)
                        throw Invalid("truncated PAPX length");
                    prefix = 2;
                    length = page[offset + 1] * 2;
                }
                else if (paragraph)
                {
                    length = length * 2 - 1;
                }
                if (length > page.Length - 1 - offset - prefix)
                    throw Invalid("formatting record exceeds its FKP");

                var recordBytes = occupied.Slice(offset, prefix + length);
                if (recordBytes.Contains(true))
                    throw Invalid("overlapping FKP property records");
                recordBytes.Fill(true);
                var properties = page.Slice(offset + prefix, length);
                if (paragraph)
                    (alignment, inTable, tableRowMark) = ReadParagraphProperties(properties, styleKinds, features);
                else
                    (style, special, separator) = ReadCharacterProperties(properties, fonts, styleKinds, features);
                recordRanges[recordIndex] = (byte)(i + 1);
            }
            ranges.Add(new(start, (int)next, style, alignment, special, separator, inTable, tableRowMark));
            start = (int)next;
        }
    }

    private static (OcsWordStyle Style, bool Special, bool Separator) ReadCharacterProperties(ReadOnlySpan<byte> properties,
        StyleFont[] fonts, byte[] styleKinds, ContentFeatures features)
    {
        var style = default(OcsWordStyle);
        string? ascii = null, eastAsia = null, highAnsi = null, complexScript = null;
        var hint = OcsWordFontHint.Default;
        bool? complexBold = null;
        bool? complexItalic = null;
        int? complexSize = null;
        bool special = false;
        bool separator = false;
        while (!properties.IsEmpty)
        {
            ushort opcode = ReadOpcode(properties);
            int length = opcode switch
            {
                0x0835 or 0x0836 or 0x0837 or 0x0855 or 0x085C or 0x085D or 0x2A3E or 0x2A42 or
                0x2859 or 0x286F or 0x2A48 or 0x2A53 or 0x2A86 => 1,
                0x4A30 or 0x4A43 or 0x4A61 or 0x4A4F or 0x4A50 or 0x4A51 or 0x4A5E => 2,
                0x6815 or 0x6816 or 0x6870 or 0x6A03 => 4,
                _ => throw Invalid($"unsupported character sprm 0x{opcode:X4}")
            };
            var operand = ReadOperand(ref properties, length);
            switch (opcode)
            {
                case 0x4A30: // sprmCIstd
                    ValidateStyleReference(U16(operand, 0), 2, styleKinds);
                    features.Unsupported ??= "named character styles are unsupported";
                    break;
                case 0x0835: // sprmCFBold
                    style = style with { Bold = ReadToggle(operand[0]) };
                    break;
                case 0x0836: // sprmCFItalic
                    style = style with { Italic = ReadToggle(operand[0]) };
                    break;
                case 0x0837: // sprmCFStrike
                    style = style with { Strike = ReadToggle(operand[0]) };
                    break;
                case 0x085C: // sprmCFBoldBi
                    complexBold = ReadToggle(operand[0]);
                    break;
                case 0x085D: // sprmCFItalicBi
                    complexItalic = ReadToggle(operand[0]);
                    break;
                case 0x0855: // sprmCFSpec. Checked against the field table when reading the story.
                    if (operand[0] != 1)
                        throw Invalid("unexpected special character formatting");
                    special = true;
                    break;
                case 0x6A03: // Word sets sprmCPicLocation to zero on separator marks.
                    if (separator || U32(operand, 0) != 0)
                        throw Invalid("unexpected picture location");
                    separator = true;
                    break;
                case 0x2A3E: // sprmCKul
                    if (operand[0] is 2 or 3 or 4 or 6 or 7 or 9 or 10 or 11 or
                        0x14 or 0x17 or 0x19 or 0x1A or 0x1B or 0x27 or 0x2B or 0x37)
                        features.Unsupported ??= "unsupported underline pattern";
                    else if (operand[0] > 1)
                        throw Invalid("invalid underline pattern");
                    style = style with { Underline = operand[0] == 1 };
                    break;
                case 0x2859 when operand[0] is >= 1 and <= 6: // sprmCSfxText
                case 0x2A53 when ReadToggle(operand[0]): // sprmCFDStrike
                    features.Unsupported ??= "unsupported text effect";
                    break;
                case 0x2A48 when operand[0] is 1 or 2: // sprmCIss
                    features.Unsupported ??= "superscript or subscript is unsupported";
                    break;
                case 0x2859 or 0x2A53 or 0x2A48:
                    throw Invalid($"unexpected operand for character sprm 0x{opcode:X4}");
                case 0x2A42: // sprmCIco
                    style = style with { ColorRgb = ReadPaletteColor(operand[0]) };
                    break;
                case 0x4A43: // sprmCHps
                    style = style with { HalfPoints = ReadSize(operand) };
                    break;
                case 0x4A4F: // sprmCRgFtc0
                    ascii = Font(operand);
                    break;
                case 0x4A50: // sprmCRgFtc1
                    eastAsia = Font(operand);
                    break;
                case 0x4A51: // sprmCRgFtc2
                    highAnsi = Font(operand);
                    break;
                case 0x4A5E: // sprmCFtcBi
                    complexScript = Font(operand);
                    break;
                case 0x2A86: // sprmCNeedFontFixup (MS-DOC 2.9.81 FFM)
                    if (operand[0] is 1 or 2 or 4)
                        features.Unsupported ??= "font substitution is unsupported";
                    else if (operand[0] != 0)
                        throw Invalid("invalid font substitution operand");
                    break;
                case 0x286F: // sprmCIdctHint
                    hint = operand[0] switch
                    {
                        0 or 0xFF => OcsWordFontHint.Default,
                        1 => OcsWordFontHint.EastAsia,
                        2 => OcsWordFontHint.ComplexScript,
                        _ => throw Invalid("invalid script hint")
                    };
                    break;
                case 0x4A61: // sprmCHpsBi
                    complexSize = ReadSize(operand);
                    break;
                case 0x6870: // sprmCCv
                    style = style with { ColorRgb = ReadColor(operand) };
                    break;
                // sprmCRsidProp and sprmCRsidText are save identifiers.
                // Tracked deletion and revision markup use other SPRMs.
            }
        }
        if ((complexBold is bool bold && bold != style.Bold) ||
            (complexItalic is bool italic && italic != style.Italic) ||
            (complexSize is int size && size != style.HalfPoints))
            features.Unsupported ??= "complex-script character formatting differs from the regular formatting";
        if (ascii is not null || eastAsia is not null || highAnsi is not null || complexScript is not null ||
            hint != OcsWordFontHint.Default)
            style = style with { Fonts = new(ascii, highAnsi, eastAsia, complexScript, hint) };
        if (separator && !special)
            throw Invalid("separator has no special character formatting");
        return (style, special, separator);

        string Font(ReadOnlySpan<byte> value)
        {
            var font = fonts[ValidateFontIndex(U16(value, 0), fonts.Length)];
            if (font.Charset == 2) throw Invalid("symbol-encoded text is unsupported");
            return font.Name;
        }
    }

    private static int ReadSize(ReadOnlySpan<byte> operand)
    {
        int size = U16(operand, 0);
        return size is >= 2 and <= 1638 ? size : throw Invalid("unsupported character size");
    }

    private static (OcsWordAlignment Alignment, bool InTable, bool RowMark) ReadParagraphProperties(
        ReadOnlySpan<byte> properties, byte[] styleKinds, ContentFeatures features)
    {
        if (properties.Length < 2)
            throw Invalid("truncated PAPX style index");
        if (U16(properties, 0) != 0)
        {
            ValidateStyleReference(U16(properties, 0), 1, styleKinds);
            features.Unsupported ??= "non-Normal paragraph styles are unsupported";
        }
        properties = properties[2..];
        var alignment = OcsWordAlignment.Left;
        OcsWordAlignment? logicalAlignment = null;
        bool inTable = false;
        bool tableMark = false;
        int list = 0;
        int? listLevel = null;
        while (!properties.IsEmpty)
        {
            ushort opcode = ReadOpcode(properties);
            int length = opcode switch
            {
                0x2403 or 0x2405 or 0x2406 or 0x2407 or 0x2416 or 0x2417 or 0x2461 or 0x260A => 1,
                0x4600 or 0x460B or 0xA413 or 0xA414 => 2,
                0x6412 or 0x6467 => 4,
                _ => throw Invalid($"unsupported paragraph sprm 0x{opcode:X4}")
            };
            var operand = ReadOperand(ref properties, length);
            switch (opcode)
            {
                case 0x2403 or 0x2461:
                    if (operand[0] > (opcode == 0x2403 ? 5 : 9))
                        throw Invalid("invalid paragraph alignment");
                    if (operand[0] > 3)
                        features.Unsupported ??= "unsupported paragraph alignment";
                    else if (opcode == 0x2461) // sprmPJc supersedes sprmPJc80 when both exist.
                        logicalAlignment = (OcsWordAlignment)operand[0];
                    else
                        alignment = (OcsWordAlignment)operand[0];
                    break;
                case 0x2405 or 0x2406 or 0x2407 when operand[0] == 1: // Keep, keep with next, page break before.
                    features.Unsupported ??= "unsupported paragraph pagination formatting";
                    break;
                case 0x2416 when operand[0] == 1: // sprmPFInTable
                    inTable = true;
                    break;
                case 0x2417 when operand[0] == 1: // sprmPFTtp
                    tableMark = true;
                    break;
                case 0x4600: // sprmPIstd
                    ValidateStyleReference(U16(operand, 0), 1, styleKinds);
                    if (U16(operand, 0) == 0)
                        throw Invalid("unexpected direct Normal paragraph style");
                    features.Unsupported ??= "non-Normal paragraph styles are unsupported";
                    break;
                case 0x260A when operand[0] <= 8 || operand[0] == 12: // sprmPIlvl
                    listLevel = operand[0];
                    break;
                case 0x460B when Math.Abs((int)unchecked((short)U16(operand, 0))) is >= 1 and <= 2046: // sprmPIlfo
                    list = Math.Abs((int)unchecked((short)U16(operand, 0)));
                    break;
                case 0x6412 when U16(operand, 2) <= 1: // sprmPDyaLine
                case 0xA413 or 0xA414: // sprmPDyaBefore and sprmPDyaAfter
                    features.Unsupported ??= "direct paragraph spacing is unsupported";
                    break;
                case 0x6467: // sprmPRsid
                    break;
                default:
                    throw Invalid($"unexpected operand for paragraph sprm 0x{opcode:X4}");
            }
        }
        if (tableMark && !inTable)
            throw Invalid("table row mark outside a table");
        if (inTable)
            features.Unsupported ??= "tables are unsupported";
        if (list != 0 || listLevel is not null)
        {
            if (list == 0 || list > features.ListLevels.Length ||
                (listLevel is int level && level != 12 && level >= features.ListLevels[list - 1]))
                throw Invalid("invalid paragraph list reference");
            features.Unsupported ??= "paragraph lists are unsupported";
        }
        return (logicalAlignment ?? alignment, inTable, tableMark);
    }

    private static void ValidateStyleReference(int index, byte kind, byte[] styleKinds)
    {
        if (index >= styleKinds.Length || styleKinds[index] != kind)
            throw Invalid("missing or invalid formatting style reference");
    }

    private static ushort ReadOpcode(ReadOnlySpan<byte> properties) => properties.Length >= 2
        ? U16(properties, 0)
        : throw Invalid("truncated formatting sprm");

    private static ReadOnlySpan<byte> ReadOperand(ref ReadOnlySpan<byte> properties, int size)
    {
        if (properties.Length - 2 < size)
            throw Invalid("truncated formatting operand");
        var operand = properties.Slice(2, size);
        properties = properties[(2 + size)..];
        return operand;
    }

    private static bool ReadToggle(byte value) => value switch
    {
        // Normal has no bold, italic, or strikethrough in the supported source.
        0 or 0x80 => false,
        1 or 0x81 => true,
        _ => throw Invalid("invalid character toggle")
    };

    private static uint? ReadPaletteColor(byte index) => index switch
    {
        0 => null,
        1 => 0x000000,
        2 => 0x0000FF,
        3 => 0x00FFFF,
        4 => 0x00FF00,
        5 => 0xFF00FF,
        6 => 0xFF0000,
        7 => 0xFFFF00,
        8 => 0xFFFFFF,
        9 => 0x000080,
        10 => 0x008080,
        11 => 0x008000,
        12 => 0x800080,
        13 => 0x800000,
        14 => 0x808000,
        15 => 0x808080,
        16 => 0xC0C0C0,
        _ => throw Invalid("invalid character palette color")
    };

    private static uint? ReadColor(ReadOnlySpan<byte> value) => value[3] switch
    {
        0 => (uint)(value[0] << 16 | value[1] << 8 | value[2]),
        0xFF when value[0] == 0 && value[1] == 0 && value[2] == 0 => null,
        _ => throw Invalid("unsupported COLORREF operand")
    };
}
