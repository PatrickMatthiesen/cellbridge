namespace CellBridge.FssHttpB.OfficeCollaboration;

internal static partial class OcsWordBinaryWriter
{
    private const uint MaxWordId = 0x7FFFFFFF;
    private const uint UnspecifiedTextId = 0x77777777;

    private static void ValidateParagraphIds(OcsWordParagraph paragraph, HashSet<uint> reservedIds)
    {
        if (paragraph.ParagraphId > MaxWordId || paragraph.TextId > MaxWordId)
            throw new InvalidDataException("A Word paragraph or text ID exceeds the supported 31-bit range.");
        if (paragraph.ParagraphId != 0 && !reservedIds.Add(paragraph.ParagraphId))
            throw new InvalidDataException("The Word document contains duplicate paragraph IDs.");
    }

    private static uint ResolveDocumentId(uint id, OcsWordParagraph[] paragraphs, CancellationToken ct)
    {
        if (id > MaxWordId)
            throw new InvalidDataException("The Word document ID exceeds the supported 31-bit range.");
        if (id != 0)
            return id;

        // Derive a stable fallback from the UTF-16LE story, including paragraph
        // marks. Formatting and how a paragraph is split into runs do not affect it.
        uint hash = 2166136261;
        foreach (var paragraph in paragraphs)
        {
            ct.ThrowIfCancellationRequested();
            foreach (var run in paragraph.Runs)
            {
                foreach (var character in run.Text)
                    hash = HashCodeUnit(hash, character);
            }
            hash = HashCodeUnit(hash, '\r');
        }

        return Math.Max(1u, hash & MaxWordId);
    }

    private static uint HashCodeUnit(uint hash, char character)
    {
        const uint fnvPrime = 16777619;
        hash = unchecked((hash ^ ((uint)character & 0xFF)) * fnvPrime);
        return unchecked((hash ^ ((uint)character >> 8)) * fnvPrime);
    }

    private static int ParagraphIdsLength(int count) => sizeof(int) + count * 3 * sizeof(int);

    private static void WriteParagraphIds(BinaryWriter writer, OcsWordParagraph[] paragraphs,
        HashSet<uint> reservedIds, CancellationToken ct)
    {
        // Parids stores paragraph-mark CPs before the corresponding ID pairs.
        var cp = 0;
        foreach (var paragraph in paragraphs)
        {
            ct.ThrowIfCancellationRequested();
            foreach (var run in paragraph.Runs)
                cp += run.Text.Length;
            writer.Write(cp);
            cp++; // Count the paragraph mark before the next paragraph.
        }
        writer.Write(cp + 2); // OCSB2's terminal CP.

        uint nextId = 1;
        foreach (var paragraph in paragraphs)
        {
            ct.ThrowIfCancellationRequested();
            var id = paragraph.ParagraphId;
            if (id == 0)
            {
                while (reservedIds.Contains(nextId))
                    nextId++;
                id = nextId++;
            }
            writer.Write(id);
            writer.Write(paragraph.TextId == 0 ? UnspecifiedTextId : paragraph.TextId);
        }
    }
}
