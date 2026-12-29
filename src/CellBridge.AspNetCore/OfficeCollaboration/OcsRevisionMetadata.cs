using System.Buffers;
using System.Globalization;
using System.IO.Compression;
using System.IO.Hashing;
using System.Xml;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

internal readonly record struct OcsRevisionMetadata(long Last, long? Saved)
{
    internal const string IndexPath = "alt/xl/revisionEx/revIndex.xml";
    internal const string WorkbookPath = "main/xl/workbook.xml";
    private const string StreamPrefix = "alt/xl/revisionEx/revStream";
    private const int MaxMetadataBytes = 1024 * 1024;
    private const int BufferBytes = 16 * 1024;
    private const string RevisionNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
    private const string SpreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XmlReaderSettings MetadataSettings = ReaderSettings(MaxMetadataBytes);
    private static readonly XmlReaderSettings StreamSettings = ReaderSettings(OcsBlobBudget.MaxExpandedBytes);

    private static XmlReaderSettings ReaderSettings(int maxCharacters) => new()
    {
        DtdProcessing = DtdProcessing.Prohibit,
        XmlResolver = null,
        MaxCharactersInDocument = maxCharacters
    };

    internal static OcsRevisionMetadata? ValidateAlternate(string key, OcsZipAttributes attributes, OcsBlob blob,
        CancellationToken ct)
    {
        ValidateMember(attributes, blob, ct);
        if (key.StartsWith(StreamPrefix, StringComparison.Ordinal))
        {
            var last = ReadHint<long>(attributes, blob, ct, ReadStreamRevision, revisionStream: true);
            return new(last ?? throw new OcsUnsupportedException(), null);
        }
        if (key != IndexPath || attributes.UncompressedBytes > MaxMetadataBytes ||
            attributes.CompressedBytes > MaxMetadataBytes)
            return null;

        return ReadHint<OcsRevisionMetadata>(attributes, blob, ct, static (reader, cancellation) =>
        {
            if (!reader.IsStartElement("revHdrs", RevisionNamespace) ||
                !TryReadRevision(reader, "maxRev", out long last) ||
                !TryReadRevision(reader, "savedRev", out long saved) || saved > last)
                return null;

            // Check the small index for well-formed XML without interpreting its children.
            while (reader.Read()) cancellation.ThrowIfCancellationRequested();
            return new(last, saved);
        });
    }

    // The index can arrive late or cover only a prefix of the changed streams.
    // Read just the revision numbers, without interpreting the worksheet edits.
    private static long? ReadStreamRevision(XmlReader reader, CancellationToken ct)
    {
        if (!reader.IsStartElement("revStream", RevisionNamespace)) return null;
        long highest = 0;
        while (reader.Read())
        {
            ct.ThrowIfCancellationRequested();
            if (reader.Depth != 1 || reader.NodeType != XmlNodeType.Element) continue;
            if (reader.LocalName != "xrr" || reader.NamespaceURI != RevisionNamespace ||
                !TryReadRevision(reader, "rev", out long revision) || revision == 0) return null;
            highest = Math.Max(highest, revision);
        }
        return highest == 0 ? null : highest;
    }

    internal static long? ReadSavedRevision(OcsZipAttributes attributes, OcsBlob blob, CancellationToken ct) =>
        ReadHint<long>(attributes, blob, ct, static (reader, cancellation) =>
        {
            if (!reader.IsStartElement("workbook", SpreadsheetNamespace)) return null;
            while (reader.Read())
            {
                cancellation.ThrowIfCancellationRequested();
                if (reader.Depth == 1 && reader.NodeType == XmlNodeType.Element &&
                    reader.LocalName == "revisionPtr" && reader.NamespaceURI == RevisionNamespace)
                    return TryReadRevision(reader, "revIDLastSave", out long saved) ? saved : null;
            }
            return null;
        });

    internal static void ValidateMember(OcsZipAttributes attributes, OcsBlob blob, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (!blob.Complete || attributes.CompressedBytes != blob.Length || attributes.Method is not (0 or 8) ||
            (attributes.Method == 0 && attributes.CompressedBytes != attributes.UncompressedBytes))
            throw new InvalidDataException("Invalid OCS ZIP member attributes.");

        using var source = blob.OpenRead();
        using var bounded = new OfficePackageValidation.BoundedSubStream(source, 0, blob.Length,
            requireDeflateEnd: attributes.Method == 8);
        using var inflater = attributes.Method == 8
            ? new DeflateStream(bounded, CompressionMode.Decompress, leaveOpen: true) : null;
        var payload = (Stream?)inflater ?? bounded;
        var crc = new Crc32();
        long expanded = 0;
        byte[] buffer = ArrayPool<byte>.Shared.Rent(BufferBytes);
        try
        {
            while (true)
            {
                ct.ThrowIfCancellationRequested();
                int count = payload.Read(buffer, 0, BufferBytes);
                if (count == 0) break;
                expanded += count;
                if (expanded > attributes.UncompressedBytes)
                    throw new InvalidDataException("OCS ZIP member exceeds its expanded length.");
                crc.Append(buffer.AsSpan(0, count));
            }

            ct.ThrowIfCancellationRequested();
            // The inflater rewinds unused input on the seekable bounded stream.
            if (expanded != attributes.UncompressedBytes || bounded.Position != bounded.Length)
                throw new InvalidDataException("OCS ZIP member length mismatch.");
            if (crc.GetCurrentHashAsUInt32() != attributes.Crc32)
                throw new InvalidDataException("OCS ZIP member CRC-32 mismatch.");
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
        }
    }

    private static T? ReadHint<T>(OcsZipAttributes attributes, OcsBlob blob, CancellationToken ct,
        Func<XmlReader, CancellationToken, T?> read, bool revisionStream = false) where T : struct
    {
        ct.ThrowIfCancellationRequested();
        if (!blob.Complete || attributes.Method is not (0 or 8)) return null;

        // Bound compressed input as well as parsed XML. A workbook pointer usually appears near the start.
        using var source = blob.OpenRead();
        var limit = revisionStream ? OcsBlobBudget.MaxRoomBytes : MaxMetadataBytes;
        using var bounded = new OfficePackageValidation.BoundedSubStream(source, 0, Math.Min(blob.Length, limit));
        using var inflater = attributes.Method == 8
            ? new DeflateStream(bounded, CompressionMode.Decompress, leaveOpen: true) : null;
        try
        {
            using var reader = XmlReader.Create((Stream?)inflater ?? bounded, revisionStream ? StreamSettings : MetadataSettings);
            var hint = read(reader, ct);
            ct.ThrowIfCancellationRequested();
            return hint;
        }
        catch (Exception exception) when (exception is XmlException or InvalidDataException)
        {
            // The caller decides whether the XML is required. ZIP validation runs separately.
            ct.ThrowIfCancellationRequested();
            return null;
        }
    }

    private static bool TryReadRevision(XmlReader reader, string attribute, out long value) =>
        long.TryParse(reader.GetAttribute(attribute), NumberStyles.None, CultureInfo.InvariantCulture, out value);
}
