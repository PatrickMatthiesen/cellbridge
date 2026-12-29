using System.Buffers;
using System.Text;

namespace CellBridge.FssHttpB.OfficeCollaboration;

internal static partial class OcsWordBinaryReader
{
    private const int MaxStyleTableBytes = 64 * 1024;
    private static readonly UnicodeEncoding StyleEncoding = new(false, false, true);

    // Word rewrites the font indices in Stshi when it adds a font. ReadNativeDocument
    // checks the resulting face names and defaults against the original package.
    // The catalog of named styles cannot be edited by this projection.
    internal static void ValidateStyleChanges(Stream prior, Stream incoming, CancellationToken ct)
    {
        int length = StreamLength(prior);
        if (length != StreamLength(incoming) || length > MaxStyleTableBytes)
            throw Invalid("changed Word style catalog");
        var oldBuffer = ArrayPool<byte>.Shared.Rent(length);
        var newBuffer = ArrayPool<byte>.Shared.Rent(length);
        try
        {
            ReadAt(prior, 0, oldBuffer.AsSpan(0, length), length);
            ReadAt(incoming, 0, newBuffer.AsSpan(0, length), length);
            ReadOnlySpan<byte> oldStyles = oldBuffer.AsSpan(0, length);
            ReadOnlySpan<byte> newStyles = newBuffer.AsSpan(0, length);
            var before = ReadStyleBlock(ref oldStyles);
            var after = ReadStyleBlock(ref newStyles);
            if (before.Length < 22 || before.Length != after.Length ||
                !before[..12].SequenceEqual(after[..12]))
                throw Invalid("changed Word style catalog header");
            int defaults = 22 + U16(before, 6) * 4;
            if (defaults > before.Length || !before[20..defaults].SequenceEqual(after[20..defaults]))
                throw Invalid("changed latent Word styles");

            for (var i = 0; i < U16(before, 0); i++)
            {
                ct.ThrowIfCancellationRequested();
                var previous = ReadStyleBlock(ref oldStyles);
                var current = ReadStyleBlock(ref newStyles);
                if (previous.SequenceEqual(current)) continue;
                // MS-DOC StdfBase.fHasUpe is undefined. Word toggles it on
                // built-in headings when merging a peer's text changes.
                if (previous.Length < 2 || current.Length != previous.Length ||
                    (U16(previous, 0) ^ U16(current, 0)) != 0x4000 ||
                    !previous[2..].SequenceEqual(current[2..]))
                    throw Invalid("changed named Word style");
            }
            if (!oldStyles.IsEmpty || !newStyles.IsEmpty)
                throw Invalid("trailing Word style definitions");
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(oldBuffer, clearArray: true);
            ArrayPool<byte>.Shared.Return(newBuffer, clearArray: true);
        }
    }

    internal static void ValidateStyles(Stream styles, Stream fonts, OcsWordDefaults expected, CancellationToken ct)
        => ReadStyles(styles, new(0, StreamLength(styles)), fonts, new(0, StreamLength(fonts)), expected, ct, out _);

    private static StyleFont[] ReadStyles(Stream styles, Extent styleRange, Stream fonts, Extent fontRange,
        OcsWordDefaults? expected, CancellationToken ct, out byte[] styleKinds)
    {
        ct.ThrowIfCancellationRequested();
        int styleLength = styleRange.Length;
        int fontLength = fontRange.Length;
        if (styleLength > MaxStyleTableBytes || fontLength > MaxStyleTableBytes)
            throw Invalid("stylesheet or font table exceeds the supported size");

        var pool = ArrayPool<byte>.Shared;
        byte[] sheetBuffer = pool.Rent(styleLength);
        byte[]? fontBuffer = null;
        try
        {
            fontBuffer = pool.Rent(fontLength);
            var sheet = sheetBuffer.AsSpan(0, styleLength);
            var fontTable = fontBuffer.AsSpan(0, fontLength);
            ReadAt(styles, styleRange.Start, sheet, styleRange.End);
            ReadAt(fonts, fontRange.Start, fontTable, fontRange.End);
            var faces = ReadStyleFonts(fontTable, ct);
            styleKinds = expected is null ? [] : ValidateStylesheet(sheet, faces, expected, ct);
            return faces;
        }
        finally
        {
            pool.Return(sheetBuffer, clearArray: true);
            if (fontBuffer is not null)
                pool.Return(fontBuffer, clearArray: true);
        }
    }

    private static byte[] ValidateStylesheet(ReadOnlySpan<byte> records, StyleFont[] faces,
        OcsWordDefaults expected, CancellationToken ct)
    {
        var header = ReadStyleBlock(ref records);
        if (header.Length < 18 || header.Length == 19)
            throw Invalid("truncated stylesheet header");

        int count = U16(header, 0);
        int baseLength = U16(header, 2);
        if (count == 0 || count > 0xFFF || baseLength is not (10 or 18))
            throw Invalid("unsupported stylesheet header");

        // Stshif supplies font defaults. StshiB and Normal can override them.
        int asciiFont = ValidateFontIndex(U16(header, 12), faces.Length);
        int eastAsianFont = ValidateFontIndex(U16(header, 14), faces.Length);
        int otherFont = ValidateFontIndex(U16(header, 16), faces.Length);
        int bidiFont = header.Length >= 20 ? ValidateFontIndex(U16(header, 18), faces.Length) : otherFont;
        var inherited = new InheritedStyle(asciiFont, eastAsianFont, otherFont, bidiFont);
        if (header.Length > 20)
            ReadStyleHeaderDefaults(header, faces.Length, ref inherited);

        // The FKP reader admits only Normal paragraphs with direct character
        // formatting. Other catalog styles cannot affect the accepted story.
        bool defaultCharacterStyle = false;
        var kinds = new byte[count];
        for (int index = 0; index < count; index++)
        {
            ct.ThrowIfCancellationRequested();
            var style = ReadStyleBlock(ref records);
            if (style.IsEmpty && index != 0)
                continue;
            if (style.Length < baseLength + 4)
                throw Invalid("truncated style definition");

            int identifier = U16(style, 0) & 0xFFF;
            if (index == 0)
            {
                if (identifier != 0)
                    throw Invalid("style zero is not Normal");
                ReadInheritedStyle(style, baseLength, true, faces.Length, ref inherited);
                kinds[index] = 1;
            }
            else if (identifier == 0x41)
            {
                if (defaultCharacterStyle)
                    throw Invalid("duplicate Default Paragraph Font style");
                defaultCharacterStyle = true;
                ReadInheritedStyle(style, baseLength, false, faces.Length, ref inherited);
                kinds[index] = 2;
            }
            else if (identifier == 0)
            {
                throw Invalid("duplicate Normal style");
            }
            else
            {
                kinds[index] = ClassifiableNamedStyleKind(style, baseLength, index);
            }
        }
        if (!records.IsEmpty)
            throw Invalid("trailing stylesheet data");

        inherited.Validate(faces, expected);
        return kinds;
    }

    private static byte ClassifiableNamedStyleKind(ReadOnlySpan<byte> style, int baseLength, int index)
    {
        int kind = U16(style, 2) & 15;
        if (kind is not (1 or 2 or 4) || (U16(style, 4) & 15) != (kind == 1 ? 2 : 1))
            return 0;
        var data = style[baseLength..];
        int nameBytes = 2 * U16(data, 0);
        if (nameBytes == 0 || nameBytes > data.Length - 4 || U16(data, nameBytes + 2) != 0)
            return 0;
        try
        {
            StyleEncoding.GetCharCount(data.Slice(2, nameBytes));
            data = data[(nameBytes + 4)..];
            if (kind == 1)
            {
                var paragraph = ReadStyleBlock(ref data, padded: true);
                if (paragraph.Length < 2 || U16(paragraph, 0) != index)
                    return 0;
            }
            _ = ReadStyleBlock(ref data, padded: true);
            return data.IsEmpty ? (byte)kind : (byte)0;
        }
        catch (Exception error) when (error is InvalidDataException or DecoderFallbackException)
        {
            // An unrecognized catalog entry doesn't affect a Normal-only story.
            return 0;
        }
    }

    private static void ReadStyleHeaderDefaults(ReadOnlySpan<byte> header, int fonts, ref InheritedStyle inherited)
    {
        if (header.Length < 22 || U16(header, 20) != 4)
            throw Invalid("unsupported latent style record size");
        int offset = 22 + 4 * U16(header, 6); // One LATSDF per built-in style.
        if (offset > header.Length)
            throw Invalid("truncated latent styles");
        var defaults = header[offset..];
        if (defaults.IsEmpty)
            return;

        var chpx = ReadStyleDefaultGroup(ref defaults);
        ReadInheritedCharacterProperties(chpx, fonts, ref inherited);
        ReadInheritedParagraphProperties(ReadStyleDefaultGroup(ref defaults), ref inherited);
        if (!defaults.IsEmpty)
            throw Invalid("trailing stylesheet defaults");
    }

    private static ReadOnlySpan<byte> ReadStyleDefaultGroup(ref ReadOnlySpan<byte> data)
    {
        if (data.Length < 4 || U32(data, 0) > data.Length - 4)
            throw Invalid("invalid stylesheet default property length");
        int length = (int)U32(data, 0);
        var group = data.Slice(4, length);
        data = data[(4 + length)..];
        return group;
    }

    private static void ReadInheritedStyle(ReadOnlySpan<byte> style, int baseLength, bool normal,
        int fonts, ref InheritedStyle inherited)
    {
        int nextAndCount = U16(style, 4);
        if (U16(style, 2) != (normal ? 0xFFF1 : 0xFFF2) ||
            (nextAndCount & 15) != (normal ? 2 : 1) ||
            (normal && (nextAndCount >> 4) != 0) ||
            U16(style, 6) != style.Length ||
            (baseLength == 18 && U16(style, 10) != 0))
            throw Invalid("unsupported inherited style definition");

        var data = style[baseLength..];
        int nameBytes = 2 * U16(data, 0);
        if (nameBytes > data.Length - 4 || U16(data, 2 + nameBytes) != 0)
            throw Invalid("invalid inherited style name");
        data = data[(nameBytes + 4)..];
        if (normal)
        {
            var papx = ReadStyleBlock(ref data, padded: true);
            if (papx.Length < 2 || U16(papx, 0) != 0)
                throw Invalid("invalid Normal paragraph defaults");
            ReadInheritedParagraphProperties(papx[2..], ref inherited);
        }

        var chpx = ReadStyleBlock(ref data, padded: true);
        if (normal)
            ReadInheritedCharacterProperties(chpx, fonts, ref inherited);
        else if (!chpx.IsEmpty)
            throw Invalid("unsupported Default Paragraph Font formatting");
        if (!data.IsEmpty)
            throw Invalid("trailing inherited style data");
    }

    private static ReadOnlySpan<byte> ReadStyleBlock(ref ReadOnlySpan<byte> data, bool padded = false)
    {
        if (data.Length < 2)
            throw Invalid("truncated stylesheet record");
        int length = U16(data, 0);
        int padding = padded ? length & 1 : 0;
        if (length + padding > data.Length - 2)
            throw Invalid("invalid stylesheet record length");
        var block = data.Slice(2, length);
        data = data[(2 + length + padding)..];
        return block;
    }

    private static void ReadInheritedParagraphProperties(ReadOnlySpan<byte> properties, ref InheritedStyle inherited)
    {
        while (!properties.IsEmpty)
        {
            ushort opcode = ReadOpcode(properties);
            switch (opcode)
            {
                case 0x2640: // sprmPOutLvl explicitly identifies an ordinary body paragraph.
                    if (ReadOperand(ref properties, 1)[0] != 9)
                        throw Invalid("inherited outline level is unsupported");
                    break;
                case 0x6412: // sprmPDyaLine
                    var line = ReadOperand(ref properties, 4);
                    if (U16(line, 2) != 1)
                        throw Invalid("unsupported Normal line spacing mode");
                    inherited.Line = U16(line, 0);
                    break;
                case 0xA413: // sprmPDyaBefore
                    inherited.SpaceBefore = U16(ReadOperand(ref properties, 2), 0);
                    break;
                case 0xA414: // sprmPDyaAfter
                    inherited.SpaceAfter = U16(ReadOperand(ref properties, 2), 0);
                    break;
                default:
                    throw Invalid($"unsupported inherited paragraph sprm 0x{opcode:X4}");
            }
        }
    }

    private static void ReadInheritedCharacterProperties(ReadOnlySpan<byte> properties, int fonts, ref InheritedStyle inherited)
    {
        ushort? legacyLanguage = null;
        ushort? language = null;
        while (!properties.IsEmpty)
        {
            ushort opcode = ReadOpcode(properties);
            int size = opcode switch
            {
                0x0875 => 1, // sprmCFNoProof
                0x4A43 or 0x484B or 0x4A4F or 0x4A50 or 0x4A51 or 0x4A5E or 0x4A61 or
                0x485F or 0x486D or 0x486E or 0x4873 or 0x4874 => 2,
                _ => throw Invalid($"unsupported inherited character sprm 0x{opcode:X4}")
            };
            var operand = ReadOperand(ref properties, size);
            ushort value = size == 1 ? operand[0] : U16(operand, 0);
            switch (opcode)
            {
                case 0x4A43: inherited.HalfPoints = value; break; // sprmCHps
                case 0x484B: inherited.KernHalfPoints = value; break; // sprmCHpsKern
                case 0x4A4F: inherited.AsciiFont = ValidateFontIndex(value, fonts); break;
                case 0x4A50: inherited.EastAsianFont = ValidateFontIndex(value, fonts); break;
                case 0x4A51: inherited.OtherFont = ValidateFontIndex(value, fonts); break;
                case 0x4A5E:
                    inherited.BidiFont = ValidateFontIndex(value, fonts);
                    inherited.ExplicitBidiFont = true;
                    break;
                case 0x4A61: inherited.BidiHalfPoints = value; break; // sprmCHpsBi
                case 0x486D: legacyLanguage = value; break; // sprmCRgLid0_80
                case 0x4873: language = value; break; // sprmCRgLid0
                case 0x0875 when value > 1:
                    throw Invalid("invalid style proofing flag");
            }
        }

        inherited.Language = language ?? legacyLanguage ?? inherited.Language;
    }

    private static int ValidateFontIndex(int index, int count) =>
        index < count ? index : throw Invalid("stylesheet font index is outside the font table");

    private static StyleFont[] ReadStyleFonts(ReadOnlySpan<byte> data, CancellationToken ct)
    {
        const int fixedLength = 40; // FFN prefix, PANOSE, and font signature.
        if (data.Length < 4 || U16(data, 2) != 0)
            throw Invalid("unsupported stylesheet font table");
        int count = U16(data, 0);
        data = data[4..];
        if (count == 0 || count > data.Length / (fixedLength + 4))
            throw Invalid("invalid stylesheet font count");

        var fonts = new StyleFont[count];
        for (int i = 0; i < fonts.Length; i++)
        {
            ct.ThrowIfCancellationRequested();
            if (data.IsEmpty)
                throw Invalid("truncated stylesheet font table");
            int length = data[0] + 1;
            if (length < fixedLength + 4 || length > data.Length || (length & 1) != 0)
                throw Invalid("invalid stylesheet font record length");
            int alternate = data[5];
            var names = data[fixedLength..length];
            int nameBytes = alternate == 0 ? names.Length : alternate * 2;
            if (nameBytes > names.Length)
                throw Invalid("invalid alternate font name offset");
            string primary = ReadFontName(names[..nameBytes]);
            if (alternate != 0)
                _ = ReadFontName(names[nameBytes..]);
            fonts[i] = new(primary, data[4], alternate != 0);
            data = data[length..];
        }
        if (!data.IsEmpty)
            throw Invalid("trailing stylesheet font data");
        return fonts;
    }

    private static string ReadFontName(ReadOnlySpan<byte> data)
    {
        if (data.Length < 4 || U16(data, data.Length - 2) != 0)
            throw Invalid("invalid stylesheet font name");
        string name;
        try
        {
            name = StyleEncoding.GetString(data[..^2]);
        }
        catch (DecoderFallbackException)
        {
            throw Invalid("invalid stylesheet font name encoding");
        }
        if (string.IsNullOrWhiteSpace(name) || name.Trim().Length != name.Length ||
            name.Any(c => char.IsControl(c) || c is '\uFFFE' or '\uFFFF'))
            throw Invalid("invalid stylesheet font name");
        return name;
    }

    private readonly record struct StyleFont(string Name, byte Charset, bool HasAlternate)
    {
        internal bool Matches(string name) =>
            Charset is 0 or 1 && !HasAlternate && Name.Equals(name, StringComparison.OrdinalIgnoreCase);
    }

    private struct InheritedStyle(int asciiFont, int eastAsianFont, int otherFont, int bidiFont)
    {
        internal int AsciiFont = asciiFont;
        internal int EastAsianFont = eastAsianFont;
        internal int OtherFont = otherFont;
        internal int BidiFont = bidiFont;
        internal bool ExplicitBidiFont;
        internal int HalfPoints = 20;
        internal int BidiHalfPoints = 20;
        internal int KernHalfPoints;
        internal int Line = 240;
        internal int SpaceBefore;
        internal int SpaceAfter;
        internal ushort Language;

        internal readonly void Validate(StyleFont[] fonts, OcsWordDefaults expected)
        {
            var bidi = fonts[ValidateFontIndex(BidiFont, fonts.Length)];
            if (!fonts[ValidateFontIndex(AsciiFont, fonts.Length)].Matches(expected.FontName) ||
                !fonts[ValidateFontIndex(EastAsianFont, fonts.Length)].Matches(expected.FontName) ||
                !fonts[ValidateFontIndex(OtherFont, fonts.Length)].Matches(expected.FontName) ||
                // Word supplies its built-in complex-script fallback in Stshif even for a common face.
                !(bidi.Matches(expected.FontName) || (!ExplicitBidiFont && bidi.Matches("Times New Roman"))))
                throw Invalid("inherited font differs from the supported document defaults");
            if (HalfPoints != expected.HalfPoints || BidiHalfPoints != expected.HalfPoints ||
                KernHalfPoints != expected.KernHalfPoints)
                throw Invalid("inherited font size or kerning differs from the supported document defaults");
            if (Line != expected.Line || SpaceBefore != expected.SpaceBefore || SpaceAfter != expected.SpaceAfter)
                throw Invalid("inherited paragraph spacing differs from the supported document defaults");
            // Word substitutes system or custom locale identifiers for an unspecified default.
            if (Language != expected.Language && expected.Language != 0 &&
                Language is not (0 or 0x0400 or 0x0800 or 0x0C00 or 0x1000 or 0x1400 or 0x2000))
                throw Invalid("inherited language differs from the supported document defaults");
        }
    }
}
