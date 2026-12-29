namespace CellBridge.FssHttpB.OfficeCollaboration;

internal static partial class OcsWordBinaryReader
{
    private const int DopSlot = 31;
    private const int ParidsSlot = 183;
    private static readonly (int Slot, string Name, bool Required)[] NativeExternalStreams =
    [
        (DopSlot, "Dop", true),
        (1, "Stsh", true),
        (15, "Sttbfffn", true),
        (113, "Rsid", false),
        (181, "Oss", false),
        (182, "ColorSchemeMapping", false),
        (ParidsSlot, "Parids", true)
    ];

    private static bool IsNativeExternalSlot(int slot)
    {
        foreach (var part in NativeExternalStreams)
        {
            if (part.Slot == slot)
                return true;
        }
        return false;
    }

    private static OcsWordDocument ReadNativeDocument(Stream word, Stream table, Fib fib, ReadOnlySpan<Extent> pairs,
        Func<string, Stream?>? openExternal, OcsWordDefaults? expected, uint? expectedDocumentId,
        Stream? previousStyles, CancellationToken ct)
    {
        if (openExternal is null)
            throw Invalid("an external stream resolver is required for OCSB2");

        using var styles = Open("Stsh", pairs[1], true);
        using var fonts = Open("Sttbfffn", pairs[15], true);
        var faces = ReadStyles(styles!, pairs[1], fonts!, pairs[15], expected, ct, out var styleKinds);

        using var dop = Open("Dop", pairs[DopSlot], true);
        var (documentId, compatibilityMode) = ReadNativeDop(dop!, pairs[DopSlot], expected);
        if (expectedDocumentId is uint id && documentId != id)
            throw Invalid("OCSB2 document ID differs from the saved document");

        foreach (var (slot, name, required) in NativeExternalStreams)
        {
            ct.ThrowIfCancellationRequested();
            if (slot is 1 or 15 or DopSlot or ParidsSlot) continue;
            using var external = Open(name, pairs[slot], required);
        }

        using var parids = Open("Parids", pairs[ParidsSlot], true);
        var features = new ContentFeatures();
        var document = ReadContent(word, table, fib, pairs, faces, styleKinds, features, ct);
        ReadParagraphIds(parids!, pairs[ParidsSlot], document.Paragraphs, fib.Characters, ct);
        features.RejectUnsupported();
        // Word extends Stsh when inserting a list or a header. Classify
        // those edits before checking whether a text projection preserves
        // the previously accepted style catalog.
        if (previousStyles is not null)
            ValidateStyleChanges(previousStyles, styles!, ct);
        return document with
        {
            DocumentId = documentId,
            Defaults = (expected ?? document.Defaults) with { CompatibilityMode = compatibilityMode }
        };

        Stream? Open(string name, Extent extent, bool required)
        {
            ct.ThrowIfCancellationRequested();
            if (required && extent.Length == 0)
                throw Invalid($"missing OCSB2 FIB entry for {name}");
            var opened = openExternal(name);
            if (ReferenceEquals(opened, word) || ReferenceEquals(opened, table))
                throw Invalid($"OCSB2 external stream {name} aliases an input stream");
            if (opened is null)
            {
                if (extent.Length != 0)
                    throw Invalid($"missing OCSB2 external stream {name}");
                return null;
            }
            try
            {
                if (extent.Length == 0)
                    throw Invalid($"undeclared OCSB2 external stream {name}");
                if (StreamLength(opened) != extent.Length)
                    throw Invalid($"OCSB2 external stream {name} does not match its FIB length");
                return opened;
            }
            catch
            {
                opened.Dispose();
                throw;
            }
        }
    }

    private static void ValidateDop(Stream stream, Extent dop)
    {
        const int dopBaseLength = 84;
        if (dop.Length < dopBaseLength)
            throw Invalid("truncated DopBase");
        Span<byte> flags = stackalloc byte[8];
        ReadAt(stream, dop.Start, flags, dop.End);
        // DopBase mail merge, template style linking, tracking, and document
        // protection flags. Reserved bits and markup display options vary.
        if ((flags[0] & 0x04) != 0 || (flags[5] & 0xC4) != 0 ||
            (flags[6] & 0x10) != 0 || (flags[7] & 0x42) != 0)
            throw Invalid("mail merge, linked styles, revision tracking, or document protection is unsupported");

        const int dop2003FlagsOffset = 594;
        if (dop.Length > dop2003FlagsOffset)
        {
            ReadAt(stream, dop.Start + dop2003FlagsOffset, flags[..5], dop.End);
            // Dop2003 stores the preferred document protection mode even
            // when enforcement is off. Check fEnforceDocProt separately.
            if ((flags[0] & 0x20) != 0 ||
                ((flags[4] & 0x08) != 0 && (flags[4] & 0x70) != 0x70))
                throw Invalid("enforced style lock or document protection is unsupported");
        }
    }

    private static (uint DocumentId, int CompatibilityMode) ReadNativeDop(Stream stream, Extent dop,
        OcsWordDefaults? expected)
    {
        ValidateDop(stream, dop);
        const int dop2013Length = 694;
        if (dop.Length != dop2013Length)
            throw Invalid("OCSB2 Dop must have the Dop2013 length");

        const int docIdOffset = 674; // The first field of Dop2010, retained in Dop2013.
        Span<byte> values = stackalloc byte[8];
        ReadAt(stream, dop.Start + docIdOffset, values, dop.End);
        uint id = U32(values, 0);
        if (!IsValidNativeWordId(id))
            throw Invalid("invalid OCSB2 document ID");
        // OCSB2 stores compatibility mode in the next field, reserved in MS-DOC.
        uint mode = U32(values, 4);
        if (mode is not (11 or 12 or 14 or 15))
            throw Invalid("unsupported OCSB2 compatibility mode");
        if (expected is not null &&
            mode != (expected.CompatibilityMode == 0 ? 11 : expected.CompatibilityMode))
            throw Invalid("OCSB2 compatibility mode differs from the saved document");
        return (id, (int)mode);
    }

    // MS-DOC 2.8.24. Plcflad tracks language detection work, not the language
    // formatting of a run. Native Word can include trailing positions past ccpText.
    private static void ValidateLanguageDetection(Stream table, Extent extent, CancellationToken ct)
    {
        if (extent.Length == 0) return;
        if (extent.Length < 4 || (extent.Length - 4) % 6 != 0)
            throw Invalid("invalid language detection table length");

        int ranges = (extent.Length - 4) / 6;
        int states = extent.Start + (ranges + 1) * 4;
        uint previous = 0;
        for (int offset = extent.Start; offset < states; offset += 4)
        {
            ct.ThrowIfCancellationRequested();
            uint cp = ReadDword(table, offset, states);
            if (cp < previous || cp > int.MaxValue)
                throw Invalid("invalid language detection position");
            previous = cp;
        }

        // LadSpls permits fError only on dirty or edited ranges.
        Span<byte> bytes = stackalloc byte[2];
        for (int offset = states; offset < extent.End; offset += 2)
        {
            ct.ThrowIfCancellationRequested();
            ReadAt(table, offset, bytes, extent.End);
            if (U16(bytes, 0) is not (2 or 3 or 4 or 5 or 7 or 8 or 0x13 or 0x14))
                throw Invalid("invalid language detection state");
        }
    }

    private static void ValidateEmptyTable(Stream table, Extent extent, ReadOnlySpan<byte> empty)
    {
        if (extent.Length == 0)
            return;
        Span<byte> bytes = stackalloc byte[empty.Length];
        if (extent.Length != empty.Length)
            throw Invalid("unsupported command, list, or template data");
        ReadAt(table, extent.Start, bytes, extent.End);
        if (!bytes.SequenceEqual(empty))
            throw Invalid("unsupported command, list, or template data");
    }

    private static int ValidateHeaderTable(Stream word, Stream table, Extent extent, Fib fib, Piece[] pieces,
        int sections, CancellationToken ct)
    {
        // Plcfhdd contains six separator stories, then six stories per section,
        // followed by the end of the last story and one undefined CP.
        const int separatorStories = 6;
        if (extent.Length != 8 + 4 * (separatorStories + 6 * sections))
            throw Invalid("invalid header story table length");
        uint previous = 0;
        int separatorLength = 0;
        bool hasStoryText = false;
        for (int offset = extent.Start; offset < extent.End - 4; offset += 4)
        {
            ct.ThrowIfCancellationRequested();
            uint cp = ReadDword(table, offset, extent.End);
            if ((offset == extent.Start && cp != 0) || cp < previous || cp >= fib.HeaderCharacters)
                throw Invalid("invalid header story character position");
            if (offset == extent.Start + 4 * separatorStories)
                separatorLength = (int)cp;
            if (cp != previous)
            {
                bool headerOrFooter = (offset - extent.Start) / 4 > separatorStories;
                int guard = fib.Characters + (int)cp - 1;
                if (ReadStoryCharacter(word, pieces, guard) != '\r' ||
                    (headerOrFooter && (cp - previous < 2 || ReadStoryCharacter(word, pieces, guard - 1) != '\r')))
                    throw Invalid("missing header story paragraph marks");
                hasStoryText = true;
            }
            previous = cp;
        }
        if (!hasStoryText || previous != fib.HeaderCharacters - 1)
            throw Invalid("header story table does not cover its declared text");
        return separatorLength;
    }

    private static FieldMark[] ReadFields(Stream table, Extent extent, int characters, CancellationToken ct)
    {
        if (extent.Length == 0)
            return [];
        if (extent.Length < 16 || (extent.Length - 4) % 6 != 0)
            throw Invalid("invalid field table length");
        int count = (extent.Length - 4) / 6;
        if (count > Math.Min(characters, OcsWordDocument.MaxRuns))
            throw Invalid("too many field markers");
        int records = extent.Start + (count + 1) * 4;
        uint terminal = ReadDword(table, records - 4, extent.End);
        if (terminal > characters)
            throw Invalid("field table ends outside the story");
        var fields = new FieldMark[count];
        Span<byte> fld = stackalloc byte[2];
        int previous = -1;
        char prior = '\0';
        for (int i = 0; i < count; i++)
        {
            ct.ThrowIfCancellationRequested();
            uint cp = ReadDword(table, extent.Start + i * 4, extent.End);
            if ((previous >= 0 && cp <= previous) || cp >= terminal)
                throw Invalid("invalid field character position");
            ReadAt(table, records + i * 2, fld, extent.End);
            char marker = (char)(fld[0] & 0x1F);
            string? keyword = marker == '\u0013' ? fld[1] switch
            {
                0x1A => "NUMPAGES",
                0x1B => "NUMWORDS",
                0x1C => "NUMCHARS",
                0x1F => "DATE",
                0x20 => "TIME",
                0x21 => "PAGE",
                0x41 => "SECTION",
                0x42 => "SECTIONPAGES",
                _ => null
            } : null;
            switch (marker)
            {
                // OLE, nested, and unrecognized fields retain the invalid classification.
                case '\u0013' when (prior is '\0' or '\u0015') && keyword is not null:
                case '\u0014' when prior == '\u0013':
                case '\u0015' when (prior is '\u0013' or '\u0014') &&
                    (fld[1] & 0x42) == 0 && ((fld[1] & 0x80) != 0) == (prior == '\u0014'):
                    break;
                default:
                    throw Invalid("unexpected field type or field marker sequence");
            }
            fields[i] = new((int)cp, marker, keyword);
            previous = (int)cp;
            prior = marker;
        }
        if (prior != '\u0015')
            throw Invalid("unterminated field table");
        return fields;
    }

    private static void ValidateFieldText(Stream word, Piece[] pieces, FieldMark[] fields, int storyStart,
        CancellationToken ct)
    {
        for (int i = 0; i < fields.Length; i++)
        {
            ct.ThrowIfCancellationRequested();
            var field = fields[i];
            int cp = storyStart + field.Cp;
            if (ReadStoryCharacter(word, pieces, cp) != field.Value)
                throw Invalid("field marker disagrees with its text");
            if (field.Keyword is not string keyword)
                continue;
            int end = storyStart + fields[i + 1].Cp;
            cp++;
            while (cp < end && ReadStoryCharacter(word, pieces, cp) is ' ' or '\t')
            {
                ct.ThrowIfCancellationRequested();
                cp++;
            }
            foreach (char expected in keyword)
            {
                if (cp == end || char.ToUpperInvariant(ReadStoryCharacter(word, pieces, cp++)) != expected)
                    throw Invalid("field type disagrees with its instructions");
            }
            if (cp < end && ReadStoryCharacter(word, pieces, cp) is not (' ' or '\t' or '\\'))
                throw Invalid("field type disagrees with its instructions");
        }
    }

    private static char ReadStoryCharacter(Stream word, Piece[] pieces, int cp)
    {
        if (cp < 0)
            throw Invalid("story character position is negative");
        int first = 0;
        int last = pieces.Length;
        while (first + 1 < last)
        {
            int middle = first + (last - first) / 2;
            if (pieces[middle].Cp <= cp)
                first = middle;
            else
                last = middle;
        }
        var piece = pieces[first];
        int offset = piece.Bytes.Start + (cp - piece.Cp) * piece.Width;
        Span<byte> bytes = stackalloc byte[2];
        ReadAt(word, offset, bytes[..piece.Width], piece.Bytes.End);
        return piece.Width == 1 ? ExpandByte(bytes[0]) : (char)U16(bytes, 0);
    }

    private static int[] ReadLists(Stream table, ReadOnlySpan<Extent> pairs, Fib fib, byte[] styleKinds,
        CancellationToken ct)
    {
        var definitions = pairs[73];
        var overrides = pairs[74];
        if (definitions.Length is 0 or 2 && overrides.Length is 0 or 4)
        {
            ValidateEmptyTable(table, definitions, [0, 0]);
            ValidateEmptyTable(table, overrides, [0, 0, 0, 0]);
            ValidateListMetadata(table, pairs, 0, styleKinds);
            return [];
        }
        if (definitions.Length < 30 || (definitions.Length - 2) % 28 != 0 || overrides.Length < 24)
            throw Invalid("invalid list table lengths");
        int count = (definitions.Length - 2) / 28;
        uint overrideCount = ReadDword(table, overrides.Start, overrides.End);
        if (count > 2046 || overrideCount is 0 or > 2046 || ReadWord(table, definitions.Start, definitions.End) != count ||
            overrides.Length != 4 + overrideCount * 20)
            throw Invalid("invalid list table counts or unsupported list overrides");
        ValidateListMetadata(table, pairs, count, styleKinds);

        int levelsEnd = StreamLength(table);
        for (int i = 0; i < pairs.Length; i++)
        {
            if (!IsNativeExternalSlot(i) && pairs[i].Length != 0 && pairs[i].Start >= definitions.End)
                levelsEnd = Math.Min(levelsEnd, pairs[i].Start);
        }
        var definitionsById = new Dictionary<uint, int>();
        Span<byte> record = stackalloc byte[28];
        // OCSB2 uses 32-bit property lengths in LVLF.
        Span<byte> levelHeader = stackalloc byte[36];
        int levelOffset = definitions.End;
        for (int i = 0; i < count; i++)
        {
            ct.ThrowIfCancellationRequested();
            ReadAt(table, definitions.Start + 2 + i * 28, record, definitions.End);
            int levels = (record[26] & 1) != 0 ? 1 : 9;
            if (!definitionsById.TryAdd(U32(record, 0), levels))
                throw Invalid("duplicate list definition ID");
            for (int level = 0; level < levels; level++)
            {
                // The LVLs follow PlfLst and are outside the FIB's PlfLst length.
                ReadAt(table, levelOffset, levelHeader, levelsEnd);
                uint characterBytes = U32(levelHeader, 24);
                uint paragraphBytes = U32(levelHeader, 28);
                int properties = levelOffset + levelHeader.Length;
                if ((long)characterBytes + paragraphBytes > levelsEnd - properties)
                    throw Invalid("list property data exceeds its table");
                int text = properties + (int)(characterBytes + paragraphBytes);
                int textBytes = 2 * ReadWord(table, text, levelsEnd);
                if (textBytes > levelsEnd - text - 2)
                    throw Invalid("list numbering text exceeds its table");
                levelOffset = text + 2 + textBytes;
            }
        }
        var result = new int[(int)overrideCount];
        int data = overrides.Start + 4 + result.Length * 16;
        for (int i = 0; i < result.Length; i++)
        {
            ct.ThrowIfCancellationRequested();
            ReadAt(table, overrides.Start + 4 + i * 16, record[..16], overrides.End);
            uint cp = ReadDword(table, data + i * 4, overrides.End);
            if (record[12] != 0 || record[13] != 0 || (cp != uint.MaxValue && cp >= fib.Characters) ||
                !definitionsById.TryGetValue(U32(record, 0), out result[i]))
                throw Invalid("invalid or unrecognized list override");
        }
        return result;
    }

    private static void ValidateListMetadata(Stream table, ReadOnlySpan<Extent> pairs, int count, byte[] styleKinds)
    {
        // Word writes an empty name and an empty template entry per standard
        // list. Even a document without lists can have the two STTB headers.
        ValidateEmptyEntries(pairs[91]); // SttbListNames
        ValidateEmptyEntries(pairs[96]); // SttbRgtplc

        var styles = pairs[99];
        if (styles.Length == 0) return;
        // Recognize a single Dofrh of type dofrtRglstsf. Other record
        // types describe framesets and cannot identify a list edit.
        if (count == 0 || styles.Length < 16 || ReadDword(table, styles.Start, styles.End) != styles.Length ||
            ReadDword(table, styles.Start + 4, styles.End) != 6)
            throw Invalid("invalid list style record");
        uint entries = ReadDword(table, styles.Start + 8, styles.End);
        if (entries > count || styles.Length != 12 + 4 * entries)
            throw Invalid("invalid list style count");
        for (int offset = styles.Start + 12; offset < styles.End; offset += 4)
        {
            uint item = ReadDword(table, offset, styles.End);
            if ((item & 0xFFFF) >= count || (item >> 28) != 0)
                throw Invalid("invalid list index or unsupported custom list style");
            ValidateStyleReference((int)(item >> 16), 4, styleKinds);
        }

        void ValidateEmptyEntries(Extent extent)
        {
            if (extent.Length == 0) return;
            if (extent.Length != 6 + 2 * count ||
                ReadWord(table, extent.Start, extent.End) != ushort.MaxValue ||
                ReadWord(table, extent.Start + 2, extent.End) != count)
                throw Invalid("invalid list string table");
            for (int i = extent.Start + 4; i < extent.End; i += 2)
                if (ReadWord(table, i, extent.End) != 0)
                    throw Invalid("unsupported list names or templates");
        }
    }

    private static ushort ReadWord(Stream stream, int offset, int limit)
    {
        Span<byte> bytes = stackalloc byte[2];
        ReadAt(stream, offset, bytes, limit);
        return U16(bytes, 0);
    }

    private static OcsWordSection ReadSections(Stream word, Stream table, Fib fib, Extent index,
        Piece[] pieces, bool[] occupiedPages, ContentFeatures features, CancellationToken ct)
    {
        // PlcfSed has one more CP than it has 12-byte Sed records.
        if (index.Length < 20 || (index.Length - 4) % 16 != 0)
            throw Invalid("invalid section table length");
        int count = (index.Length - 4) / 16;
        if (count > Math.Min(fib.Characters, OcsWordDocument.MaxParagraphs))
            throw Invalid("too many sections");
        int records = index.Start + (count + 1) * 4;
        uint terminal = ReadDword(table, records - 4, index.End);
        if (ReadDword(table, index.Start, index.End) != 0 ||
            (terminal != fib.Characters && terminal != fib.Characters + 2 && terminal != fib.TotalCharacters))
            throw Invalid("section does not cover the main story");

        var breaks = count == 1 ? [] : new int[count - 1];
        var geometry = new OcsWordSection();
        var extents = count == 1 ? null : new List<Extent>();
        Span<byte> sed = stackalloc byte[12];
        for (int i = 0; i < count; i++)
        {
            ct.ThrowIfCancellationRequested();
            if (i < breaks.Length)
            {
                uint next = ReadDword(table, index.Start + (i + 1) * 4, index.End);
                if (next == 0 || next >= fib.Characters || (i != 0 && next - 1 <= breaks[i - 1]))
                    throw Invalid("invalid section boundary");
                breaks[i] = (int)next - 1;
            }
            ReadAt(table, records + i * 12, sed, index.End);
            var (current, extent) = ReadSectionProperties(word, fib, U32(sed, 2), features);
            if (i == 0)
                geometry = current;
            if (extent.Length == 0)
                continue;
            if (OverlapsPiece(pieces, extent))
                throw Invalid("overlapping WordDocument text and section data");
            extents?.Add(extent);
            MarkOccupied(extent, occupiedPages);
        }
        if (extents is not null)
        {
            extents.Sort(static (left, right) => left.Start.CompareTo(right.Start));
            for (int i = 1; i < extents.Count; i++)
            {
                if (extents[i] != extents[i - 1] && extents[i].Overlaps(extents[i - 1]))
                    throw Invalid("overlapping section property records");
            }
            features.SectionBreaks = breaks;
            features.Unsupported ??= "multiple sections are unsupported";
        }
        return geometry;
    }

    private static bool OverlapsPiece(Piece[] physical, Extent extent)
    {
        int first = 0;
        int last = physical.Length;
        while (first < last)
        {
            int middle = first + (last - first) / 2;
            if (physical[middle].Bytes.End <= extent.Start)
                first = middle + 1;
            else
                last = middle;
        }
        return first < physical.Length && physical[first].Bytes.Overlaps(extent);
    }

    private static (OcsWordSection Geometry, Extent Bytes) ReadSectionProperties(Stream word, Fib fib,
        uint offset, ContentFeatures features)
    {
        if (offset == uint.MaxValue)
            return (new(), default);
        if (offset < fib.HeaderLength || offset > fib.WordLength)
            throw Invalid("section properties are outside WordDocument");

        Span<byte> bytes = stackalloc byte[256];
        ReadAt(word, (int)offset, bytes[..2], fib.WordLength);
        int length = U16(bytes, 0);
        if (length > bytes.Length)
            throw Invalid("section properties exceed the supported size");
        ReadAt(word, (int)offset + 2, bytes[..length], fib.WordLength);
        ReadOnlySpan<byte> properties = bytes[..length];
        var geometry = new OcsWordSection();
        while (!properties.IsEmpty)
        {
            ushort opcode = ReadOpcode(properties);
            int size = opcode switch
            {
                0x3005 or 0x3009 or 0x300A or 0x301D => 1,
                0x500B or 0x5042 or 0x900C or 0x9031 or 0x5032 or
                0xB017 or 0xB018 or 0xB01F or 0xB020 or 0xB021 or 0xB022 or
                0x9023 or 0x9024 or 0xB025 => 2,
                0x7030 or 0x703A => 4,
                _ => throw Invalid($"unsupported section sprm 0x{opcode:X4}")
            };
            var operand = ReadOperand(ref properties, size);
            int value = size == 1 ? operand[0] : U16(operand, 0);
            if ((opcode == 0x500B && value is >= 1 and <= 43) ||
                (opcode == 0x3009 && value is >= 0 and <= 4) ||
                (opcode == 0x300A && value == 1))
            {
                features.Unsupported ??= "unsupported section layout";
                continue;
            }
            geometry = opcode switch
            {
                0x301D when value is 1 or 2 => geometry with { Landscape = value == 2 },
                0xB01F when value is >= 144 and <= 31680 => geometry with { Width = value },
                0xB020 when value is >= 144 and <= 31680 => geometry with { Height = value },
                0xB021 when value <= 31680 => geometry with { Left = value },
                0xB022 when value <= 31680 => geometry with { Right = value },
                0x9023 when unchecked((short)value) is >= -31665 and <= 31665 =>
                    geometry with { Top = unchecked((short)value) },
                0x9024 when unchecked((short)value) is >= -31665 and <= 31665 =>
                    geometry with { Bottom = unchecked((short)value) },
                0xB017 when value <= 31680 => geometry with { Header = value },
                0xB018 when value <= 31680 => geometry with { Footer = value },
                0xB025 when value <= 31680 => geometry with { Gutter = value },
                0x900C when value <= 31680 => geometry with { ColumnSpace = value },
                0x9031 when value is >= 1 and <= 31680 => geometry with { LinePitch = value },
                0x3005 when value == 1 => geometry, // sprmSFEvenlySpaced
                0x500B when value == 0 => geometry, // sprmSCcolumns is the column count minus one.
                0x5032 when value == 0 => geometry, // sprmSClm default grid mode
                0x7030 when U32(operand, 0) == 0 => geometry, // No extra character grid pitch.
                0x703A => geometry, // sprmSRsid identifies the editing session, not a layout change.
                0x5042 when value is 0 or 2 => geometry, // Endnote numbering has no effect without endnotes.
                _ => throw Invalid($"unsupported operand for section sprm 0x{opcode:X4}")
            };
        }
        if (geometry.Left + geometry.Right + geometry.Gutter >= geometry.Width ||
            Math.Abs(geometry.Top) + Math.Abs(geometry.Bottom) >= geometry.Height ||
            Math.Max(geometry.Header, geometry.Footer) >= geometry.Height)
            throw Invalid("section margins exceed the page dimensions");
        return (geometry, new((int)offset, length + 2));
    }
}
