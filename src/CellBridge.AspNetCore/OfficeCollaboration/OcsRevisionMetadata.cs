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
        CancellationToken ct) => ValidateMemberCore(attributes, blob, ct, key);

    private static OcsRevisionMetadata? ReadIndex(XmlReader reader, CancellationToken ct)
    {
        if (!reader.IsStartElement("revHdrs", RevisionNamespace) ||
            !TryReadRevision(reader, "maxRev", out long last) ||
            !TryReadRevision(reader, "savedRev", out long saved) || saved > last)
            return null;

        // Check the small index for well-formed XML without interpreting its children.
        while (reader.Read()) ct.ThrowIfCancellationRequested();
        return new(last, saved);
    }

    // The index can arrive late or cover only a prefix of the changed streams.
    // Read just the revision numbers, without interpreting the worksheet edits.
    private static OcsRevisionMetadata? ReadStreamRevision(XmlReader reader, CancellationToken ct)
    {
        if (!reader.IsStartElement("revStream", RevisionNamespace)) return null;
        long highest = 0;
        while (reader.Read())
        {
            ct.ThrowIfCancellationRequested();
            if (reader.Depth != 1 || reader.NodeType != XmlNodeType.Element ||
                reader.LocalName != "xrr" || reader.NamespaceURI != RevisionNamespace) continue;
            if (!TryReadRevision(reader, "rev", out long revision) || revision == 0) return null;
            highest = Math.Max(highest, revision);
        }
        return highest == 0 ? null : new(highest, null);
    }

    private static long? ReadWorkbookRevision(XmlReader reader, CancellationToken ct)
    {
        if (!reader.IsStartElement("workbook", SpreadsheetNamespace)) return null;
        while (reader.Read())
        {
            ct.ThrowIfCancellationRequested();
            if (reader.Depth == 1 && reader.NodeType == XmlNodeType.Element &&
                reader.LocalName == "revisionPtr" && reader.NamespaceURI == RevisionNamespace)
                return TryReadRevision(reader, "revIDLastSave", out long saved) ? saved : null;
        }
        return null;
    }

    internal static void ValidateMember(OcsZipAttributes attributes, OcsBlob blob, CancellationToken ct) =>
        ValidateMemberCore(attributes, blob, ct);

    private static OcsRevisionMetadata? ValidateMemberCore(OcsZipAttributes attributes, OcsBlob blob, CancellationToken ct,
        string? alternateKey = null)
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
        using var payload = new MemberPayload((Stream?)inflater ?? bounded, attributes, ct);
        bool revisionStream = alternateKey?.StartsWith(StreamPrefix, StringComparison.Ordinal) == true;
        bool readIndex = alternateKey == IndexPath && attributes.UncompressedBytes <= MaxMetadataBytes &&
            attributes.CompressedBytes <= MaxMetadataBytes;
        OcsRevisionMetadata? metadata = null;
        if ((revisionStream && attributes.CompressedBytes <= OcsBlobBudget.MaxRoomBytes) || readIndex)
        {
            try
            {
                using var reader = XmlReader.Create(payload, revisionStream ? StreamSettings : MetadataSettings);
                metadata = revisionStream ? ReadStreamRevision(reader, ct) : ReadIndex(reader, ct);
            }
            catch (XmlException)
            {
                // ZIP validation still applies even when XML metadata cannot be read.
            }
        }

        payload.ValidateToEnd(bounded);
        return revisionStream && metadata is null ? throw new OcsUnsupportedException() : metadata;
    }

    internal static long? ReadSavedRevision(OcsZipAttributes attributes, OcsBlob blob, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (!blob.Complete || attributes.Method is not (0 or 8)) return null;

        // Bound compressed input as well as parsed XML. A workbook pointer usually appears near the start.
        using var source = blob.OpenRead();
        using var bounded = new OfficePackageValidation.BoundedSubStream(source, 0, Math.Min(blob.Length, MaxMetadataBytes));
        using var inflater = attributes.Method == 8
            ? new DeflateStream(bounded, CompressionMode.Decompress, leaveOpen: true) : null;
        try
        {
            using var reader = XmlReader.Create((Stream?)inflater ?? bounded, MetadataSettings);
            var hint = ReadWorkbookRevision(reader, ct);
            ct.ThrowIfCancellationRequested();
            return hint;
        }
        catch (Exception exception) when (exception is XmlException or InvalidDataException)
        {
            // The saved revision pointer is optional.
            ct.ThrowIfCancellationRequested();
            return null;
        }
    }

    private static bool TryReadRevision(XmlReader reader, string attribute, out long value) =>
        long.TryParse(reader.GetAttribute(attribute), NumberStyles.None, CultureInfo.InvariantCulture, out value);

    private sealed class MemberPayload(Stream inner, OcsZipAttributes attributes, CancellationToken ct) : Stream
    {
        private readonly Crc32 crc = new();
        private long expanded;
        private bool eof;

        public override int Read(byte[] buffer, int offset, int count)
        {
            ValidateBufferArguments(buffer, offset, count);
            ct.ThrowIfCancellationRequested();
            if (count == 0 || eof) return 0;

            int read = inner.Read(buffer, offset, Math.Min(count, BufferBytes));
            expanded += read;
            if (expanded > attributes.UncompressedBytes)
                throw new InvalidDataException("OCS ZIP member exceeds its expanded length.");
            crc.Append(buffer.AsSpan(offset, read));
            eof = read == 0;
            return read;
        }

        internal void ValidateToEnd(OfficePackageValidation.BoundedSubStream bounded)
        {
            if (!eof)
            {
                // XML can stop before consuming the member, even when the XML reader has buffered ahead.
                byte[] buffer = ArrayPool<byte>.Shared.Rent(BufferBytes);
                try
                {
                    while (Read(buffer, 0, BufferBytes) != 0) { }
                }
                finally
                {
                    ArrayPool<byte>.Shared.Return(buffer, clearArray: true);
                }
            }

            ct.ThrowIfCancellationRequested();
            // The inflater rewinds unused input on the seekable bounded stream.
            if (expanded != attributes.UncompressedBytes || bounded.Position != bounded.Length)
                throw new InvalidDataException("OCS ZIP member length mismatch.");
            if (crc.GetCurrentHashAsUInt32() != attributes.Crc32)
                throw new InvalidDataException("OCS ZIP member CRC-32 mismatch.");
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
