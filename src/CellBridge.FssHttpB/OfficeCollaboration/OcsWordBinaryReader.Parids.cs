namespace CellBridge.FssHttpB.OfficeCollaboration;

internal static partial class OcsWordBinaryReader
{
    private static bool IsValidNativeWordId(uint value) => value is > 0 and <= int.MaxValue;

    private static void ReadParagraphIds(Stream stream, Extent extent, OcsWordParagraph[] paragraphs,
        int characters, CancellationToken ct)
    {
        const int positionBytes = sizeof(uint);
        const int identityBytes = 2 * sizeof(uint);
        int count = paragraphs.Length;
        int idsStart = extent.Start + (count + 1) * positionBytes;
        if (extent.Length != positionBytes + count * (positionBytes + identityBytes))
            throw Invalid("Parids length does not match the main story paragraph count");
        if (ReadDword(stream, idsStart - positionBytes, extent.End) != characters + 2)
            throw Invalid("invalid terminal Parids character position");

        // CPs refer to UTF-16 code units in logical story order. Paragraph
        // marks are implicit in the model, so count one after each run list.
        var uniqueParagraphIds = new HashSet<uint>(count);
        Span<byte> positionBuffer = stackalloc byte[PageSize / 2];
        Span<byte> identityBuffer = stackalloc byte[PageSize];
        int cp = 0;
        for (int first = 0; first < count;)
        {
            ct.ThrowIfCancellationRequested();
            int batch = Math.Min(count - first, identityBuffer.Length / identityBytes);
            ReadAt(stream, extent.Start + first * positionBytes, positionBuffer[..(batch * positionBytes)], idsStart);
            ReadAt(stream, idsStart + first * identityBytes, identityBuffer[..(batch * identityBytes)], extent.End);

            for (int i = 0; i < batch; i++)
            {
                var paragraph = paragraphs[first + i];
                foreach (var run in paragraph.Runs)
                    cp += run.Text.Length;
                if (U32(positionBuffer, i * positionBytes) != cp)
                    throw Invalid("Parids character position does not identify a paragraph mark");
                cp++;

                uint paragraphId = U32(identityBuffer, i * identityBytes);
                uint textId = U32(identityBuffer, i * identityBytes + sizeof(uint));
                if (!IsValidNativeWordId(paragraphId) || !IsValidNativeWordId(textId))
                    throw Invalid("invalid paragraph or text ID in Parids");
                if (!uniqueParagraphIds.Add(paragraphId))
                    throw Invalid("duplicate paragraph ID in Parids");
                paragraphs[first + i] = paragraph with { ParagraphId = paragraphId, TextId = textId };
            }
            first += batch;
        }
    }
}
