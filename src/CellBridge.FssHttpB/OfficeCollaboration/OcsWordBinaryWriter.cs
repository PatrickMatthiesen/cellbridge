using System.Buffers.Binary;
using System.Text;

namespace CellBridge.FssHttpB.OfficeCollaboration;

internal static partial class OcsWordBinaryWriter
{
    private const int PageSize = 512;
    private const int TextOffset = 4 * PageSize;
    private static readonly UnicodeEncoding Utf16 = new(bigEndian: false, byteOrderMark: false, throwOnInvalidBytes: true);

    internal delegate void WritePrepared(OcsWordOutput output, CancellationToken ct);

    internal static void Write(OcsWordDocument document, OcsWordOutput output, CancellationToken ct) =>
        Prepare(document, ct)(output, ct);

    // Check eligibility and compute the formatting page boundaries without
    // emitting any streams. The caller must keep the validated model unchanged.
    internal static WritePrepared Prepare(OcsWordDocument document, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        ValidateSection(document.Section);
        ValidateDefaults(document.Defaults);
        var fonts = new FontCatalog(document.Defaults.FontName);
        var paragraphs = document.Paragraphs.Length == 0 ? [new OcsWordParagraph([])] : document.Paragraphs;
        var (characterCount, reservedIds) = Validate(paragraphs, fonts, ct);
        var documentId = ResolveDocumentId(document.DocumentId, paragraphs, ct);
        var textEnd = TextOffset + characterCount * sizeof(char);
        var firstChpxPage = (textEnd + PageSize - 1) / PageSize;

        // Compute the FKP boundaries before writing the FIB. Regenerate the pages
        // during emission, retaining only one page and the boundary indexes.
        var chpxEnds = new List<int>();
        var papxEnds = new List<int>();
        WriteChpxPages(paragraphs, fonts, chpxEnds, null, ct);
        WritePapxPages(paragraphs, papxEnds, null, ct);
        var firstPapxPage = firstChpxPage + chpxEnds.Count;
        var sectionOffset = (firstPapxPage + papxEnds.Count) * PageSize;
        var wordLength = sectionOffset + SectionLength;
        var layout = new TableLayout(chpxEnds.Count, papxEnds.Count);
        if (wordLength > OcsWordDocument.MaxStreamBytes || layout.End > OcsWordDocument.MaxStreamBytes)
            throw new InvalidDataException("The generated Word binary streams exceed the supported size.");
        ct.ThrowIfCancellationRequested();

        return Emit;

        void Emit(OcsWordOutput output, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            WriteFib(output.Body, wordLength, textEnd, characterCount, layout, document.Defaults, paragraphs.Length,
                fonts.ByteLength);
            WriteText(output.Body, paragraphs, cancellationToken);
            WriteZeros(output.Body, firstChpxPage * PageSize - textEnd);
            WriteChpxPages(paragraphs, fonts, null, output.Body, cancellationToken);
            WritePapxPages(paragraphs, null, output.Body, cancellationToken);
            WriteSection(output.Body, document.Section);

            cancellationToken.ThrowIfCancellationRequested();
            using var table = new BinaryWriter(output.Table, Utf16, leaveOpen: true);
            WriteTable(table, characterCount, sectionOffset, chpxEnds, firstChpxPage, papxEnds, firstPapxPage);
            WriteExternalParts(output, document.Defaults, fonts, documentId, paragraphs, reservedIds, cancellationToken);
        }
    }

    private static (int Characters, HashSet<uint> ReservedIds) Validate(OcsWordParagraph[] paragraphs, FontCatalog fonts,
        CancellationToken ct)
    {
        if (paragraphs.Length > OcsWordDocument.MaxParagraphs)
            throw new InvalidDataException("The Word document has too many paragraphs.");

        var characters = paragraphs.Length; // Include each paragraph mark.
        var runs = 0;
        var reservedIds = new HashSet<uint>();
        foreach (var paragraph in paragraphs)
        {
            ct.ThrowIfCancellationRequested();
            if (paragraph is null || paragraph.Runs is null)
                throw new InvalidDataException("A Word paragraph or its run array is missing.");
            ValidateParagraphIds(paragraph, reservedIds);
            if (paragraph.Alignment is < OcsWordAlignment.Left or > OcsWordAlignment.Justify)
                throw new InvalidDataException("Unsupported Word paragraph alignment.");
            ValidateStyle(paragraph.Mark);
            if (paragraph.Runs.Length > OcsWordDocument.MaxRuns - runs)
                throw new InvalidDataException("The Word document has too many runs.");
            runs += paragraph.Runs.Length;

            foreach (var run in paragraph.Runs)
            {
                ct.ThrowIfCancellationRequested();
                if (run?.Text is null || run.Text.Length > OcsWordDocument.MaxRunCharacters)
                    throw new InvalidDataException("A Word run is missing text or exceeds the supported length.");
                if (run.Text.Length > OcsWordDocument.MaxCharacters - characters)
                    throw new InvalidDataException("The Word document has too many UTF-16 code units.");
                characters += run.Text.Length;
                ValidateStyle(run.Style);
                ValidateText(run.Text);
                fonts.Register(run.Style.Fonts, used: run.Text.Length != 0);
            }
            fonts.Register(paragraph.Mark.Fonts, used: true);
        }

        return (characters, reservedIds);
    }

    private static void ValidateStyle(OcsWordStyle style)
    {
        if (style.HalfPoints is < 2 or > 1638)
            throw new InvalidDataException("Word font size must be from 2 through 1638 half-points.");
        if (style.ColorRgb > 0xFFFFFF)
            throw new InvalidDataException("Word text color must be a 24-bit RGB value.");
    }

    private static void ValidateText(string text)
    {
        foreach (var character in text)
        {
            if ((character < ' ' && character is not ('\t' or '\v')) || character is '\uFFFE' or '\uFFFF')
                throw new InvalidDataException("A Word run contains an unsupported control character.");
        }

        try
        {
            _ = Utf16.GetByteCount(text);
        }
        catch (EncoderFallbackException exception)
        {
            throw new InvalidDataException("A Word run contains invalid UTF-16.", exception);
        }
    }

    private static void WriteText(Stream output, OcsWordParagraph[] paragraphs, CancellationToken ct)
    {
        Span<byte> buffer = stackalloc byte[PageSize];
        foreach (var paragraph in paragraphs)
        {
            ct.ThrowIfCancellationRequested();
            foreach (var run in paragraph.Runs)
            {
                var remaining = run.Text.AsSpan();
                while (!remaining.IsEmpty)
                {
                    var count = Math.Min(remaining.Length, buffer.Length / sizeof(char));
                    if (char.IsHighSurrogate(remaining[count - 1]))
                        count--;
                    var bytes = Utf16.GetBytes(remaining[..count], buffer);
                    output.Write(buffer[..bytes]);
                    remaining = remaining[count..];
                }
            }

            BinaryPrimitives.WriteUInt16LittleEndian(buffer, '\r');
            output.Write(buffer[..sizeof(char)]);
        }
    }

    private static void WriteZeros(Stream output, int count)
    {
        Span<byte> zeros = stackalloc byte[PageSize];
        zeros.Clear();
        while (count > 0)
        {
            var size = Math.Min(count, zeros.Length);
            output.Write(zeros[..size]);
            count -= size;
        }
    }
}
