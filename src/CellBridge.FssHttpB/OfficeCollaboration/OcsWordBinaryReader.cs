using System.Buffers.Binary;
using System.Text;

namespace CellBridge.FssHttpB.OfficeCollaboration;

internal static partial class OcsWordBinaryReader
{
    private const int PageSize = 512;
    private const int FibPairOffset = 154;
    private const int NativeWordVersion = 0x0147;
    private const int SectionTable = 6;
    private const int CharacterPageTable = 12;
    private const int ParagraphPageTable = 13;
    private const int HeaderTable = 11;
    private const int MainFieldsTable = 16;
    private const int HeaderFieldsTable = 17;
    private const int PieceTable = 33;

    // The caller retains ownership of WordDocument, 1Table and previousStyles. An OCSB2
    // resolver returns a new, owned stream for each named external part.
    // Serialized direct formatting is meaningful only on the matching base style.
    internal static OcsWordDocument Read(Stream wordDocument, Stream table, CancellationToken ct,
        Func<string, Stream?>? openExternal = null, OcsWordDefaults? expected = null,
        uint? expectedDocumentId = null, Stream? previousStyles = null)
    {
        ct.ThrowIfCancellationRequested();
        int wordLength = StreamLength(wordDocument);
        int tableLength = StreamLength(table);
        Span<Extent> pairs = stackalloc Extent[200];
        var fib = ReadFib(wordDocument, wordLength, tableLength, pairs);
        ValidateTableMetadata(table, pairs, fib.Native);
        if (fib.Native)
            return ReadNativeDocument(wordDocument, table, fib, pairs, openExternal, expected, expectedDocumentId,
                previousStyles, ct);

        if (expectedDocumentId is not null || previousStyles is not null)
            throw Invalid("missing OCSB2 document ID");
        byte[] styleKinds = [];
        var fonts = pairs[15].Length == 0 && expected is null ? [] :
            ReadStyles(table, pairs[1], table, pairs[15], expected, ct, out styleKinds);
        var features = new ContentFeatures();
        var document = ReadContent(wordDocument, table, fib, pairs, fonts, styleKinds, features, ct);
        features.RejectUnsupported();
        return document;
    }

    private static OcsWordDocument ReadContent(Stream wordDocument, Stream table, Fib fib,
        ReadOnlySpan<Extent> pairs, StyleFont[] fonts, byte[] styleKinds, ContentFeatures features, CancellationToken ct)
    {
        var pieces = ReadPieces(table, fib, pairs[PieceTable], ct);
        var occupiedPages = new bool[(fib.WordLength + PageSize - 1) / PageSize];
        var physical = ValidateWordRanges(pieces, occupiedPages);
        features.Fields = ReadFields(table, pairs[MainFieldsTable], fib.Characters, ct);
        ValidateFieldText(wordDocument, pieces, features.Fields, 0, ct);
        features.ListLevels = ReadLists(table, pairs, fib, styleKinds, ct);
        var section = ReadSections(wordDocument, table, fib, pairs[SectionTable], physical, occupiedPages, features, ct);
        var characters = ReadFormattingPages(wordDocument, table, fib, pairs[CharacterPageTable],
            occupiedPages, fonts, styleKinds, features, paragraph: false, ct);
        var paragraphs = ReadFormattingPages(wordDocument, table, fib, pairs[ParagraphPageTable],
            occupiedPages, fonts, styleKinds, features, paragraph: true, ct);
        if (fib.HeaderCharacters != 0)
        {
            int separatorLength = ValidateHeaderTable(wordDocument, table, pairs[HeaderTable], fib, pieces,
                features.SectionBreaks.Length + 1, ct);
            foreach (int cp in features.SectionBreaks)
            {
                if (ReadStoryCharacter(wordDocument, pieces, cp) != '\f')
                    throw Invalid("section boundary has no section mark");
            }
            var headerFields = ReadFields(table, pairs[HeaderFieldsTable], fib.HeaderCharacters, ct);
            ValidateFieldText(wordDocument, pieces, headerFields, fib.Characters, ct);
            ValidateSecondaryStoryText(wordDocument, pieces, fib, characters, paragraphs, features.Fields,
                headerFields, separatorLength, ct);
            throw new OcsWordUnsupportedFeatureException("Word binary content: secondary text stories are unsupported.");
        }
        if (features.Fields.Length != 0)
            features.Unsupported ??= "fields are unsupported";
        if (features.ListLevels.Length != 0)
            features.Unsupported ??= "list definitions are unsupported";
        return ReadStory(wordDocument, pieces, characters, paragraphs, features, ct) with { Section = section };
    }

    private static Fib ReadFib(Stream word, int wordLength, int tableLength, Span<Extent> pairs)
    {
        Span<byte> header = stackalloc byte[FibPairOffset + 200 * 8 + 12];
        ReadAt(word, 0, header[..FibPairOffset], wordLength);
        uint meaningfulLength = U32(header, 64);
        uint characters = U32(header, 76);
        int pairCount = U16(header, 152);
        int version = U16(header, 2);
        int flags = U16(header, 10);
        bool native = version == NativeWordVersion;
        // Reject templates, AutoText, pictures, encryption and write reservations.
        if (U16(header, 0) != 0xA5EC || U16(header, 8) != 0 ||
            (flags & 0x890B) != 0 || (flags & 0x1200) != 0x1200 ||
            (header[19] & 0x04) != 0 || U32(header, 14) != 0 ||
            U16(header, 32) != 14 || U16(header, 62) != 22 ||
            meaningfulLength > wordLength || characters is 0 or > OcsWordDocument.MaxCharacters)
            throw Invalid("invalid or unsupported file information block");

        int extensionWords = (version, pairCount) switch
        {
            (NativeWordVersion, 200) => 5,
            (0x00C1, 93) => 0,
            (0x00C1, 183) => 5,
            _ => throw Invalid("unsupported file information block version")
        };
        uint headerCharacters = U32(header, 84);
        ulong secondaryCharacters = (ulong)U32(header, 80) + headerCharacters + U32(header, 92) +
            U32(header, 96) + U32(header, 100) + U32(header, 104);
        ulong totalCharacters = characters + secondaryCharacters + (secondaryCharacters == 0 ? 0u : 1u);
        if (totalCharacters > OcsWordDocument.MaxCharacters)
            throw Invalid("secondary text stories exceed the character limit");
        if (secondaryCharacters != headerCharacters)
            throw Invalid("unrecognized secondary text story layout");

        int extensionOffset = FibPairOffset + pairCount * 8;
        int headerLength = extensionOffset + 2 + extensionWords * 2;
        ReadAt(word, FibPairOffset, header[FibPairOffset..headerLength], (int)meaningfulLength);
        if (U16(header, extensionOffset) != extensionWords ||
            (extensionWords != 0 && U16(header, extensionOffset + 2) != (native ? NativeWordVersion : 0x0112)))
            throw Invalid("inconsistent file information block version");

        pairs.Clear();
        for (int i = 0; i < pairCount; i++)
        {
            // StshfOrig is undefined. FILETIME also occupies a pair slot.
            if (i is 0 or 87)
                continue;
            uint offset = U32(header, FibPairOffset + i * 8);
            uint length = U32(header, FibPairOffset + i * 8 + 4);
            if (length == 0)
                continue;
            if (native && IsNativeExternalSlot(i))
            {
                if (offset != 0 || length > OcsWordDocument.MaxStreamBytes)
                    throw Invalid($"invalid external FIB stream at slot {i}");
                pairs[i] = new(0, (int)length);
                continue;
            }
            if (i is HeaderTable or HeaderFieldsTable)
            {
                if (headerCharacters == 0)
                    throw Invalid($"unexpected header story data at slot {i}");
            }
            else if (i is not (1 or SectionTable or CharacterPageTable or ParagraphPageTable or 15 or MainFieldsTable or
                24 or DopSlot or 32 or PieceTable or 50 or 51 or 55 or 73 or 74 or 90 or 91 or 93 or
                94 or 96 or 99 or 113 or 181 or 182))
                throw Invalid($"unsupported FIB data at slot {i}");
            if (offset > tableLength || length > tableLength - offset)
                throw Invalid($"FIB data at slot {i} is outside 1Table");
            pairs[i] = new((int)offset, (int)length);
        }

        // Structural readers cannot share any of their bytes with another
        // table entry. OCSB2 external pairs refer to separate streams.
        ReadOnlySpan<int> requiredPairs = [SectionTable, CharacterPageTable, ParagraphPageTable, PieceTable];
        ReadOnlySpan<int> structuralPairs =
            [SectionTable, CharacterPageTable, ParagraphPageTable, PieceTable, HeaderTable, MainFieldsTable,
             HeaderFieldsTable, 73, 74, 91, 96, 99];
        foreach (int i in structuralPairs)
        {
            if (pairs[i].Length == 0)
            {
                if (requiredPairs.Contains(i))
                    throw Invalid($"missing FIB data at slot {i}");
                continue;
            }
            for (int j = 0; j < pairCount; j++)
            {
                if (j != i && pairs[j].Length > 0 && !(native && IsNativeExternalSlot(j)) &&
                    pairs[i].Overlaps(pairs[j]))
                    throw Invalid($"overlapping FIB data at slots {i} and {j}");
            }
        }
        return new((int)meaningfulLength, (int)characters, (int)totalCharacters, (int)headerCharacters, headerLength,
            native);
    }

    private static Piece[] ReadPieces(Stream table, Fib fib, Extent clx, CancellationToken ct)
    {
        // MS-DOC 2.9.16, 2.9.177 and 2.9.179. The full-save subset has
        // no Prc entries and no formatting attached through the Pcd.Prm.
        Span<byte> bytes = stackalloc byte[8];
        ReadAt(table, clx.Start, bytes[..5], clx.End);
        uint plcLength = U32(bytes, 1);
        if (bytes[0] != 2 || plcLength != clx.Length - 5)
            throw Invalid("invalid or unsupported CLX header");

        int plcStart = clx.Start + 5;
        int plcSize = (int)plcLength;
        if (fib.Native && plcSize % 12 == 8)
        {
            ReadAt(table, clx.End - 4, bytes[..4], clx.End);
            if (U32(bytes, 0) != 0)
                throw Invalid("unsupported OCSB2 piece table trailer");
            plcSize -= 4;
        }
        if (plcSize < 16 || (plcSize - 4) % 12 != 0)
            throw Invalid("invalid piece table length");

        int count = (plcSize - 4) / 12;
        if (count > Math.Min(fib.TotalCharacters, OcsWordDocument.MaxRuns))
            throw Invalid("too many text pieces");

        int descriptorStart = plcStart + (count + 1) * 4;
        var pieces = new Piece[count];
        int cp = (int)ReadDword(table, plcStart, clx.End);
        if (cp != 0)
            throw Invalid("the first text piece does not start at CP zero");
        for (int i = 0; i < count; i++)
        {
            ct.ThrowIfCancellationRequested();
            uint endCp = ReadDword(table, plcStart + (i + 1) * 4, clx.End);
            ReadAt(table, descriptorStart + i * 8, bytes, clx.End);
            int flags = U16(bytes, 0);
            uint storedOffset = U32(bytes, 2);
            uint offset = storedOffset & 0x3FFFFFFF;
            bool compressed = (storedOffset & 0x40000000) != 0;
            if (endCp <= cp || endCp > fib.TotalCharacters || (flags & 4) != 0 || U16(bytes, 6) != 0 ||
                (storedOffset & 0x80000000) != 0 || (compressed && (offset & 1) != 0))
                throw Invalid("invalid or unsupported piece descriptor");

            int width = compressed ? 1 : 2;
            if (compressed)
                offset /= 2;
            int length = ((int)endCp - cp) * width;
            if (offset < fib.HeaderLength || offset > fib.WordLength || length > fib.WordLength - offset)
                throw Invalid("text piece is outside WordDocument");
            pieces[i] = new(new((int)offset, length), width, (flags & 1) != 0, cp);
            cp = (int)endCp;
        }
        if (cp != fib.TotalCharacters)
            throw Invalid("piece table does not cover the declared stories");
        return pieces;
    }

    private static Piece[] ValidateWordRanges(Piece[] pieces, bool[] occupiedPages)
    {
        // CP order need not match physical file order. Sorting by FC also
        // prevents aliased pieces from repeatedly scanning an FKP range.
        var physical = (Piece[])pieces.Clone();
        Array.Sort(physical, static (a, b) => a.Bytes.Start.CompareTo(b.Bytes.Start));
        int end = 0;
        foreach (var piece in physical)
        {
            if (piece.Bytes.Start < end)
                throw Invalid("overlapping WordDocument text");
            end = piece.Bytes.End;
            MarkOccupied(piece.Bytes, occupiedPages);
        }
        return physical;
    }

    private static void MarkOccupied(Extent extent, bool[] pages)
    {
        int first = extent.Start / PageSize;
        Array.Fill(pages, true, first, (extent.End - 1) / PageSize - first + 1);
    }

    private static void ValidateSecondaryStoryText(Stream word, Piece[] pieces, Fib fib, List<FormatRange> characters,
        List<FormatRange> paragraphs, FieldMark[] mainFields, FieldMark[] headerFields, int separatorLength,
        CancellationToken ct)
    {
        Span<byte> buffer = stackalloc byte[1024];
        bool highSurrogate = false;
        int mainField = 0;
        int headerField = 0;
        foreach (var piece in pieces)
        {
            int characterIndex = FindRange(characters, piece.Bytes.Start);
            int paragraphIndex = FindRange(paragraphs, piece.Bytes.Start);
            for (int start = piece.Bytes.Start; start < piece.Bytes.End;)
            {
                ct.ThrowIfCancellationRequested();
                int length = Math.Min(buffer.Length, piece.Bytes.End - start);
                ReadAt(word, start, buffer[..length], piece.Bytes.End);
                for (int i = 0; i < length; i += piece.Width)
                {
                    int fc = start + i;
                    var character = RangeAt(characters, ref characterIndex, fc, piece.Width);
                    var paragraph = RangeAt(paragraphs, ref paragraphIndex, fc, piece.Width);
                    char value = piece.Width == 1 ? ExpandByte(buffer[i]) : (char)U16(buffer, i);
                    int cp = piece.Cp + (fc - piece.Bytes.Start) / piece.Width;
                    if (highSurrogate != char.IsLowSurrogate(value) || value is '\uFFFE' or '\uFFFF')
                        throw Invalid("invalid story character encoding");
                    highSurrogate = char.IsHighSurrogate(value);
                    if (value is >= '\u0013' and <= '\u0015')
                    {
                        if (!character.Special || character.Separator)
                            throw Invalid("field marker has no special character formatting");
                        if (cp < fib.Characters)
                            ValidateFieldMark(mainFields, ref mainField, cp, value);
                        else
                            ValidateFieldMark(headerFields, ref headerField, cp - fib.Characters, value);
                    }
                    else if (character.Special)
                    {
                        if (cp < fib.Characters || cp >= fib.Characters + separatorLength ||
                            value is not ('\u0003' or '\u0004'))
                            throw Invalid("unrecognized special character in the story");
                    }
                    else if (char.IsControl(value) && value is not ('\r' or '\f' or '\t' or '\v') &&
                        !(paragraph.InTable && value == '\a'))
                    {
                        throw Invalid("invalid control character in the story");
                    }
                }
                start += length;
            }
        }
        if (mainField != mainFields.Length || headerField != headerFields.Length)
            throw Invalid("field table has no corresponding field marker");
        if (highSurrogate || ReadStoryCharacter(word, pieces, fib.Characters - 1) != '\r' ||
            ReadStoryCharacter(word, pieces, fib.TotalCharacters - 1) != '\r')
            throw Invalid("invalid terminal story character");
    }

    private static OcsWordDocument ReadStory(Stream word, Piece[] pieces, List<FormatRange> characters,
        List<FormatRange> paragraphs, ContentFeatures features, CancellationToken ct)
    {
        Span<byte> buffer = stackalloc byte[1024];
        var story = new StoryBuilder();
        var appliedParagraphs = new bool[paragraphs.Count];
        int cp = 0;
        int fieldIndex = 0;
        int sectionIndex = 0;
        bool pendingTableRow = false;
        bool previousCellMark = false;
        foreach (var piece in pieces)
        {
            int characterIndex = FindRange(characters, piece.Bytes.Start);
            int paragraphIndex = FindRange(paragraphs, piece.Bytes.Start);
            for (int start = piece.Bytes.Start; start < piece.Bytes.End;)
            {
                ct.ThrowIfCancellationRequested();
                int length = Math.Min(buffer.Length, piece.Bytes.End - start);
                ReadAt(word, start, buffer[..length], piece.Bytes.End);
                for (int i = 0; i < length; i += piece.Width, cp++)
                {
                    int fc = start + i;
                    var character = RangeAt(characters, ref characterIndex, fc, piece.Width);
                    char value = piece.Width == 1 ? ExpandByte(buffer[i]) : (char)U16(buffer, i);
                    var paragraph = RangeAt(paragraphs, ref paragraphIndex, fc, piece.Width);
                    int paragraphEnd = paragraph.End;
                    var style = character.Style;
                    if (character.Special || value is >= '\u0013' and <= '\u0015')
                    {
                        if (!character.Special || character.Separator)
                            throw Invalid("field marker has no special character formatting");
                        ValidateFieldMark(features.Fields, ref fieldIndex, cp, value);
                        // Preserve the CP for range and Parids validation. This story is never projected.
                        value = ' ';
                    }
                    bool sectionBreak = sectionIndex < features.SectionBreaks.Length &&
                        features.SectionBreaks[sectionIndex] == cp;
                    if (sectionBreak)
                    {
                        if (value != '\f')
                            throw Invalid("section boundary has no section mark");
                        sectionIndex++;
                    }
                    bool cellMark = value == '\a' && paragraph.InTable;
                    if (paragraph.InTable)
                    {
                        if (sectionBreak || (paragraph.TableRowMark && (!cellMark || !previousCellMark)))
                            throw Invalid("invalid table row termination");
                        pendingTableRow = !paragraph.TableRowMark;
                    }
                    else if (pendingTableRow)
                    {
                        throw Invalid("unterminated table row");
                    }
                    previousCellMark = cellMark && !paragraph.TableRowMark;
                    if (value == '\r' || sectionBreak || cellMark)
                    {
                        if (piece.NoParagraphMark)
                            throw Invalid("unexpected paragraph mark in a text piece");
                        if (appliedParagraphs[paragraphIndex] ||
                            (paragraphEnd <= piece.Bytes.End && paragraphEnd != fc + piece.Width))
                            throw Invalid("paragraph mark disagrees with its formatting range");
                        appliedParagraphs[paragraphIndex] = true;
                        story.EndParagraph(style, paragraph.Alignment);
                    }
                    else
                    {
                        if (paragraphEnd == fc + piece.Width)
                            throw Invalid("paragraph range ends without a paragraph mark");
                        story.Append(value, style);
                    }
                }
                start += length;
            }
        }
        if (appliedParagraphs.AsSpan().Contains(false))
            throw Invalid("paragraph formatting has no corresponding paragraph mark");
        if (fieldIndex != features.Fields.Length)
            throw Invalid("field table has no corresponding field marker");
        if (pendingTableRow)
            throw Invalid("unterminated table row");
        return story.Build();
    }

    private static FormatRange RangeAt(List<FormatRange> ranges, ref int index, int fc, int width)
    {
        while (index < ranges.Count && ranges[index].End <= fc)
            index++;
        if (index == ranges.Count || ranges[index].Start > fc || ranges[index].End < fc + width)
            throw Invalid("a character is outside or straddles its formatting range");
        return ranges[index];
    }

    private static void ValidateFieldMark(FieldMark[] fields, ref int index, int cp, char value)
    {
        if (index == fields.Length || fields[index].Cp != cp || fields[index].Value != value)
            throw Invalid("field marker disagrees with its text or formatting");
        index++;
    }

    private static int FindRange(List<FormatRange> ranges, int fc)
    {
        int first = 0;
        int last = ranges.Count;
        while (first < last)
        {
            int mid = first + (last - first) / 2;
            if (ranges[mid].End <= fc)
                first = mid + 1;
            else
                last = mid;
        }
        if (first == ranges.Count || ranges[first].Start > fc)
            throw Invalid("text is outside its formatting page index");
        return first;
    }

    private static char ExpandByte(byte value)
    {
        // MS-DOC FcCompressed expands only the specified 0x82–0x9F values.
        const string extended =
            "\u0080\u0081\u201A\u0192\u201E\u2026\u2020\u2021" +
            "\u02C6\u2030\u0160\u2039\u0152\u008D\u008E\u008F" +
            "\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014" +
            "\u02DC\u2122\u0161\u203A\u0153\u009D\u009E\u0178";
        return value is >= 0x80 and < 0xA0 ? extended[value - 0x80] : (char)value;
    }

    private static int StreamLength(Stream stream)
    {
        if (!stream.CanRead || !stream.CanSeek)
            throw Invalid("a readable, seekable stream is required");
        long length = stream.Length;
        if (length < 0 || length > OcsWordDocument.MaxStreamBytes)
            throw Invalid("stream is outside the size limit");
        return (int)length;
    }

    private static void ReadAt(Stream stream, int offset, Span<byte> destination, int limit)
    {
        if (offset < 0 || offset > limit || destination.Length > limit - offset)
            throw Invalid("binary read is outside its declared bounds");
        stream.Position = offset;
        try
        {
            stream.ReadExactly(destination);
        }
        catch (EndOfStreamException error)
        {
            throw new InvalidDataException("Truncated Word binary stream.", error);
        }
    }

    private static uint ReadDword(Stream stream, int offset, int limit)
    {
        Span<byte> bytes = stackalloc byte[4];
        ReadAt(stream, offset, bytes, limit);
        return U32(bytes, 0);
    }

    private static ushort U16(ReadOnlySpan<byte> bytes, int offset) =>
        BinaryPrimitives.ReadUInt16LittleEndian(bytes[offset..]);

    private static uint U32(ReadOnlySpan<byte> bytes, int offset) =>
        BinaryPrimitives.ReadUInt32LittleEndian(bytes[offset..]);

    private static InvalidDataException Invalid(string reason) => new($"Word binary content: {reason}.");

    private readonly record struct Extent(int Start, int Length)
    {
        internal int End => Start + Length;
        internal bool Overlaps(Extent other) => Start < other.End && other.Start < End;
    }

    private readonly record struct Fib(int WordLength, int Characters, int TotalCharacters, int HeaderCharacters,
        int HeaderLength, bool Native);
    private readonly record struct Piece(Extent Bytes, int Width, bool NoParagraphMark, int Cp);
    private readonly record struct FormatRange(int Start, int End, OcsWordStyle Style, OcsWordAlignment Alignment,
        bool Special, bool Separator, bool InTable, bool TableRowMark);
    private readonly record struct FieldMark(int Cp, char Value, string? Keyword);

    private sealed class ContentFeatures
    {
        internal string? Unsupported { get; set; }
        internal int[] SectionBreaks { get; set; } = [];
        internal FieldMark[] Fields { get; set; } = [];
        internal int[] ListLevels { get; set; } = [];

        internal void RejectUnsupported()
        {
            if (Unsupported is not null)
                throw new OcsWordUnsupportedFeatureException($"Word binary content: {Unsupported}.");
        }
    }

    private sealed class StoryBuilder
    {
        private readonly List<OcsWordParagraph> paragraphs = [];
        private readonly List<OcsWordRun> runs = [];
        private readonly StringBuilder text = new();
        private OcsWordStyle runStyle;
        private char highSurrogate;
        private int totalRuns;
        private bool atParagraphBoundary;

        internal void Append(char value, OcsWordStyle style)
        {
            atParagraphBoundary = false;
            if (highSurrogate != 0)
            {
                if (!char.IsLowSurrogate(value) || style != runStyle)
                    throw Invalid("unpaired or differently formatted UTF-16 surrogate");
                text.Append(highSurrogate).Append(value);
                highSurrogate = '\0';
                return;
            }

            if (char.IsLowSurrogate(value) || (char.IsControl(value) && value is not ('\t' or '\v')) ||
                value is '\uFFFE' or '\uFFFF')
                throw Invalid($"unsupported story character U+{(int)value:X4}");
            int width = char.IsHighSurrogate(value) ? 2 : 1;
            if (text.Length != 0 && (style != runStyle || text.Length + width > OcsWordDocument.MaxRunCharacters))
                FlushRun();
            runStyle = style;
            if (width == 2)
                highSurrogate = value;
            else
                text.Append(value);
        }

        internal void EndParagraph(OcsWordStyle mark, OcsWordAlignment alignment)
        {
            if (highSurrogate != 0 || paragraphs.Count >= OcsWordDocument.MaxParagraphs)
                throw Invalid("invalid surrogate at paragraph end or too many paragraphs");
            FlushRun();
            paragraphs.Add(new(runs.ToArray(), mark, alignment));
            runs.Clear();
            atParagraphBoundary = true;
        }

        internal OcsWordDocument Build()
        {
            if (!atParagraphBoundary)
                throw Invalid("main story must end with a paragraph mark");
            return new(paragraphs.ToArray());
        }

        private void FlushRun()
        {
            if (text.Length == 0)
                return;
            if (++totalRuns > OcsWordDocument.MaxRuns)
                throw Invalid("too many text runs");
            runs.Add(new(text.ToString(), runStyle));
            text.Clear();
        }
    }
}
