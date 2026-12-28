using System.Buffers;
using System.Globalization;
using System.IO.Compression;
using System.IO.Hashing;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using CellBridge.Client.Excel;
using CellBridge.FssHttpB.OfficeCollaboration;

namespace CellBridge.AspNetCore;

internal sealed record OcsLogPart(OcsZipAttributes Attributes, Func<Stream> OpenRead);
internal sealed record OcsLogEdit(long Revision, Guid RevisionId, Guid SheetUid, ExcelCellEdit Edit);
internal sealed record OcsWorkbookRevision(string DocumentId, long Revision, Guid RevisionId);

internal sealed record OcsExcelLog(string DocumentId, long SavedRevision, long LastRevision, IReadOnlyList<OcsLogEdit> Edits)
{
    private const int MaxParts = 64;
    private const int MaxPartBytes = 1024 * 1024;
    private const int MaxLogBytes = 4 * MaxPartBytes;
    private const int MaxRevisions = 10_000;
    private const int MaxXmlNodes = 24_000;
    private const int MaxCellText = 32_767;
    private const string ContentTypesPath = "alt/[Content_Types].xml";
    private const string RootRelsPath = "alt/_rels/.rels";
    private const string WorkbookPath = "alt/xl/workbook.xml";
    private const string WorkbookRelsPath = "alt/xl/_rels/workbook.xml.rels";
    internal const string IndexPath = "alt/xl/revisionEx/revIndex.xml";
    private const string IndexRelsPath = "alt/xl/revisionEx/_rels/revIndex.xml.rels";
    private const string StreamDirectory = "alt/xl/revisionEx/";
    private const string WorkbookType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
    private const string IndexType = "application/vnd.ms-excel.revexindex+xml";
    private const string StreamType = "application/vnd.ms-excel.revexstream+xml";
    // StreamReader recognizes this encoding's UTF-8 preamble without detecting other encodings.
    private static readonly UTF8Encoding StrictUtf8 = new(true, true);
    private static readonly XNamespace ContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
    private static readonly XNamespace PackageRels = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace OfficeRels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace Revision = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
    private static readonly XNamespace Spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string RevisionRelationship = "http://schemas.microsoft.com/office/2014/relationships/";
    internal OcsWorkbookRevision? LoadedFrom { get; private init; }

    // On a fresh session Excel starts a new log with the last saved revision as a
    // load marker. It is an anchor in the host workbook, never another cell edit.
    internal bool Extends(OcsExcelLog previous) =>
        previous.DocumentId == DocumentId && previous.LoadedFrom == LoadedFrom &&
        previous.SavedRevision <= SavedRevision && previous.Edits.Count <= Edits.Count &&
        previous.Edits.SequenceEqual(Edits.Take(previous.Edits.Count));

    internal bool StartsAt(OcsWorkbookRevision? host) =>
        (host is null || host.DocumentId == DocumentId) &&
        (host is { Revision: > 0 } ? host == LoadedFrom : LoadedFrom is null) &&
        Edits.Count > 0 && Edits[0].Revision - 1 == (host?.Revision ?? 0);

    internal bool SavedIn(OcsWorkbookRevision? host)
    {
        // A second editor can append revisions while Excel is preparing a checkpoint.
        // In that case the uploaded workbook covers a strict prefix of the log.
        long offset = LastRevision - SavedRevision;
        return host is not null && host.DocumentId == DocumentId && host.Revision == SavedRevision &&
            offset >= 0 && offset < Edits.Count && host.RevisionId == Edits[Edits.Count - (int)offset - 1].RevisionId;
    }

    // A server checkpoint changes only savedRev in the small revision index.
    // Retain every original revStream and send the new index as a stored ZIP member.
    internal OcsLogBlob SavedIndex(OcsLogBlob current, OcsBlobBudget budget, CancellationToken ct)
    {
        var index = ReadXml(new(OcsZipAttributes.Decode(current.Value.Attributes), current.Blob.OpenRead), ct);
        index.SetAttributeValue("savedRev", LastRevision);
        index.SetAttributeValue(XNamespace.Xmlns + "r", OfficeRels.NamespaceName);
        index.SetAttributeValue(XNamespace.Xmlns + "x", Spreadsheet.NamespaceName);
        var page = ArrayPool<byte>.Shared.Rent(64 * 1024);
        try
        {
            using var output = new MemoryStream(page, 0, 64 * 1024, writable: true);
            using (var writer = XmlWriter.Create(output, new XmlWriterSettings { Encoding = Encoding.UTF8 }))
                index.WriteTo(writer);
            var bytes = page.AsSpan(0, (int)output.Position);
            var hash = new OcsBlobHash();
            hash.Append(bytes);
            var id = hash.Finish();
            uint size = (uint)bytes.Length;
            var attributes = new OcsZipAttributes(0, Crc32.HashToUInt32(bytes), size, size);
            var blob = new OcsBlob(id, bytes.Length, budget);
            try
            {
                blob.Append(bytes);
                return new(new(id, bytes.Length, attributes.Encode()), blob);
            }
            catch
            {
                blob.Dispose();
                throw;
            }
        }
        catch (NotSupportedException) { throw new OcsUnsupportedException(); }
        finally { ArrayPool<byte>.Shared.Return(page, clearArray: true); }
    }

    internal static OcsWorkbookRevision? ReadWorkbookRevision(OcsLogPart workbook, CancellationToken ct)
    {
        const string revision10 = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10";
        using var payload = new PartStream(workbook, ct);
        using var reader = XmlReader.Create(payload, new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = MaxPartBytes,
        });
        try
        {
            OcsWorkbookRevision? result = null;
            if (reader.MoveToContent() != XmlNodeType.Element || !reader.IsStartElement("workbook", Spreadsheet.NamespaceName))
                throw new InvalidDataException("Expected an Excel workbook.");
            while (reader.Read())
            {
                ct.ThrowIfCancellationRequested();
                if (reader.Depth > 128) throw new InvalidDataException("Workbook exceeds the XML depth limit.");
                if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "revisionPtr" ||
                    reader.NamespaceURI != Revision.NamespaceName) continue;
                if (reader.Depth != 1 || result is not null || reader.GetAttribute("documentId") is not { Length: > 0 and <= 256 } document ||
                    !long.TryParse(reader.GetAttribute("revIDLastSave"), NumberStyles.None, CultureInfo.InvariantCulture, out var saved) ||
                    !Guid.TryParseExact(reader.GetAttribute("uidLastSave", revision10), "B", out var id) ||
                    (id == Guid.Empty) != (saved == 0))
                    throw new InvalidDataException("Invalid Excel workbook revision pointer.");
                result = new(document, saved, id);
            }
            return result;
        }
        catch (XmlException)
        {
            throw new InvalidDataException("Invalid Excel workbook XML.");
        }
    }

    internal static OcsExcelLog Read(IReadOnlyDictionary<string, OcsLogPart> parts, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (parts.Count is < 7 or > MaxParts)
            throw new InvalidDataException("Invalid Excel revision log part count.");

        // Use ordinal paths even when the caller uses a case-insensitive dictionary.
        var remaining = new Dictionary<string, OcsLogPart>(parts, StringComparer.Ordinal);
        long packed = 0, expanded = 0;
        foreach (var part in remaining.Values)
        {
            packed += part.Attributes.CompressedBytes;
            expanded += part.Attributes.UncompressedBytes;
        }
        if (packed > MaxLogBytes || expanded > MaxLogBytes)
            throw new InvalidDataException("Excel revision log exceeds its byte limit.");

        var types = ReadContentTypes(ReadXml(Take(ContentTypesPath), ct));
        RequireSingleTarget(RootRelsPath, OfficeRels.NamespaceName + "/officeDocument", "xl/workbook.xml");
        RequireSingleTarget(WorkbookRelsPath, RevisionRelationship + "revIndex", "revisionEx/revIndex.xml");
        RequireType(WorkbookPath, WorkbookType);
        RequireType(IndexPath, IndexType);
        // The alternate package uses an empty workbook placeholder. Workbook data lives in main/.
        using (var workbook = new PartStream(Take(WorkbookPath), ct))
        {
            if (workbook.Length != 0 || workbook.ReadByte() != -1)
                throw new InvalidDataException("Unsupported alternate Excel workbook member.");
        }

        var targets = ReadRelationships(ReadXml(Take(IndexRelsPath), ct), RevisionRelationship + "revStream");
        var index = ReadXml(Take(IndexPath), ct);
        RequireShape(index, Revision + "revHdrs", "minRev", "maxRev", "docId", "endpointId", "savedRev");
        string documentId = Required(index, "docId");
        if (documentId.Length > 256 || documentId.Any(char.IsWhiteSpace))
            throw new InvalidDataException("Invalid Excel revision document ID.");
        _ = ReadGuid(index, "endpointId");
        long first = ReadRevision(index, "minRev"), last = ReadRevision(index, "maxRev");
        long saved = ReadRevision(index, "savedRev", allowZero: true);
        if (last < first || last - first >= MaxRevisions || saved < first - 1 || saved > last)
            throw new InvalidDataException("Invalid Excel revision log range.");

        var edits = new List<OcsLogEdit>();
        var revisionIds = new HashSet<Guid>();
        OcsWorkbookRevision? load = null;
        long covered = first - 1;
        foreach (var header in Children(index))
        {
            ct.ThrowIfCancellationRequested();
            RequireShape(header, Revision + "hdr", OfficeRels + "id", "minRev", "maxRev",
                "minRevUid", "maxRevUid", "time", "flags");
            RequireEmpty(header);
            long start = ReadRevision(header, "minRev"), end = ReadRevision(header, "maxRev");
            if (start - 1 != covered || end < start || end > last ||
                Required(header, "flags") != "0" ||
                !targets.Remove(Required(header, OfficeRels + "id"), out string? target) ||
                !IsNumberedName(target.AsSpan(), "revStream", ".xml"))
                throw new InvalidDataException("Invalid Excel revision stream pointer.");

            var path = StreamDirectory + target;
            RequireType(path, StreamType);
            var stream = ReadXml(Take(path), ct);
            RequireShape(stream, Revision + "revStream");
            Guid firstId = ReadGuid(header, "minRevUid"), lastId = ReadGuid(header, "maxRevUid");
            foreach (var record in Children(stream))
            {
                ct.ThrowIfCancellationRequested();
                if (covered >= end)
                    throw new InvalidDataException("Excel revision stream exceeds its indexed range.");
                covered++;
                var id = ReadGuid(record, "uid");
                if (!revisionIds.Add(id) ||
                    (covered == start && id != firstId) ||
                    (covered == end && id != lastId))
                    throw new InvalidDataException("Excel revision stream IDs disagree with the index.");
                if (covered == first && covered <= saved && record.Element(Revision + "trm") is { } marker)
                {
                    ReadLoadMarker(record, marker, covered);
                    load = new(documentId, covered, id);
                }
                else edits.Add(ReadEdit(record, covered, id));
            }
            if (covered != end)
                throw new InvalidDataException("Excel revision stream is missing indexed records.");
        }

        if (covered != last || edits.Count == 0 || targets.Count != 0 || remaining.Count != 0 || types.Count != 0)
            throw new InvalidDataException("Excel revision log contains missing or unreferenced parts.");
        return new(documentId, saved, last, edits.AsReadOnly()) { LoadedFrom = load };

        OcsLogPart Take(string path) => remaining.Remove(path, out var part) ? part
            : throw new InvalidDataException("Missing Excel revision log part.");

        void RequireType(string path, string expected)
        {
            if (!types.Remove(path, out var type) || type != expected)
                throw new InvalidDataException("Invalid Excel revision log content type.");
        }

        void RequireSingleTarget(string path, string type, string target)
        {
            var relationships = ReadRelationships(ReadXml(Take(path), ct), type);
            if (relationships.Count != 1 || relationships.Values.Single() != target)
                throw new InvalidDataException("Invalid Excel revision log relationship target.");
        }
    }

    private static Dictionary<string, string> ReadContentTypes(XElement root)
    {
        RequireShape(root, ContentTypes + "Types");
        var defaults = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["rels"] = "application/vnd.openxmlformats-package.relationships+xml",
            ["xml"] = "application/xml"
        };
        var types = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var item in Children(root))
        {
            RequireEmpty(item);
            if (item.Name == ContentTypes + "Default")
            {
                RequireShape(item, ContentTypes + "Default", "Extension", "ContentType");
                if (!defaults.Remove(Required(item, "Extension"), out var type) || type != Required(item, "ContentType"))
                    throw new InvalidDataException("Invalid Excel revision log default content type.");
                continue;
            }
            RequireShape(item, ContentTypes + "Override", "PartName", "ContentType");
            string path = Required(item, "PartName");
            if (path[0] != '/' || !types.TryAdd("alt" + path, Required(item, "ContentType")))
                throw new InvalidDataException("Invalid Excel revision log content type override.");
        }
        if (defaults.Count != 0)
            throw new InvalidDataException("Missing Excel revision log default content types.");
        return types;
    }

    private static Dictionary<string, string> ReadRelationships(XElement root, string type)
    {
        RequireShape(root, PackageRels + "Relationships");
        var relationships = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var item in Children(root))
        {
            RequireShape(item, PackageRels + "Relationship", "Id", "Type", "Target");
            RequireEmpty(item);
            string id = Required(item, "Id");
            if (!IsNumberedName(id.AsSpan(), "rId", "") || Required(item, "Type") != type ||
                !relationships.TryAdd(id, Required(item, "Target")))
                throw new InvalidDataException("Unsupported Excel revision log relationship.");
        }
        return relationships;
    }

    private static bool IsNumberedName(ReadOnlySpan<char> name, string prefix, string suffix)
    {
        if (name.Length <= prefix.Length + suffix.Length ||
            !name.StartsWith(prefix, StringComparison.Ordinal) || !name.EndsWith(suffix, StringComparison.Ordinal))
            return false;
        var digits = name[prefix.Length..(name.Length - suffix.Length)];
        return digits.Length <= 9 && digits[0] != '0' && digits.IndexOfAnyExceptInRange('0', '9') < 0;
    }

    private static void ReadLoadMarker(XElement record, XElement marker, long revision)
    {
        RequireShape(record, Revision + "xrr", "rev", "uid", "sh", "genVer", "genBld", "time");
        RequireShape(marker, Revision + "trm", "reason", "reasonEx", "size", "sizeLimit", "age");
        RequireEmpty(marker);
        if (ReadRevision(record, "rev") != revision || ReadGuid(record, "sh", allowEmpty: true) != Guid.Empty ||
            Children(record).Count() != 1 || Required(marker, "reason") != "Load" ||
            Required(marker, "reasonEx") != "Merge - MissingRevLog" || Required(marker, "size") != "0" ||
            Required(marker, "sizeLimit") != "0" || Required(marker, "age") != "0")
            throw new InvalidDataException("Unsupported Excel revision load marker.");
    }

    private static OcsLogEdit ReadEdit(XElement record, long revision, Guid id)
    {
        RequireShape(record, Revision + "xrr", "rev", "uid", "sh", "genVer", "genBld", "author", "time");
        if (ReadRevision(record, "rev") != revision)
            throw new InvalidDataException("Excel cell revisions are out of sequence.");

        var children = Children(record).ToArray();
        if (children.Length is < 1 or > 2)
            throw new InvalidDataException("Unsupported Excel revision operation.");
        var change = children[0];
        RequireShape(change, Revision + "c", "r");
        if (children.Length == 2)
        {
            var marker = children[1];
            RequireShape(marker, Revision + "l", "ur");
            RequireEmpty(marker);
            if (Required(marker, "ur") != "vba")
                throw new InvalidDataException("Unsupported Excel revision marker.");
        }

        string address = Required(change, "r");
        try
        {
            if (CellAddress.Parse(address).ToString() != address)
                throw new InvalidDataException("Noncanonical Excel revision cell address.");
        }
        catch (ArgumentException)
        {
            throw new InvalidDataException("Invalid Excel revision cell address.");
        }
        var cells = Children(change).ToArray();
        if (cells.Length != 1)
            throw new InvalidDataException("Unsupported Excel revision cell count.");
        return new(revision, id, ReadGuid(record, "sh", allowEmpty: true),
            new(address, ReadCell(cells[0])));
    }

    private static ExcelCellValue ReadCell(XElement cell)
    {
        RequireShape(cell, Revision + "c", "t");
        var values = Children(cell).ToArray();
        string? type = (string?)cell.Attribute("t");
        if (values.Length == 0 && type is null)
            return ExcelCellValue.Blank;
        if (values.Length != 1)
            throw new InvalidDataException("Unsupported Excel revision cell value.");

        if (type == "inlineStr")
        {
            RequireShape(values[0], Revision + "is");
            var text = Children(values[0]).ToArray();
            if (text.Length != 1)
                throw new InvalidDataException("Unsupported Excel revision inline string.");
            RequireShape(text[0], Spreadsheet + "t", XNamespace.Xml + "space");
            if ((string?)text[0].Attribute(XNamespace.Xml + "space") is not (null or "preserve" or "default"))
                throw new InvalidDataException("Invalid Excel revision string whitespace mode.");
            string value = ExcelPackage.DecodeString(ReadText(text[0]));
            if (value.Length > MaxCellText)
                throw new InvalidDataException("Excel revision cell string exceeds the Excel limit.");
            try
            {
                _ = StrictUtf8.GetByteCount(value);
            }
            catch (EncoderFallbackException)
            {
                throw new InvalidDataException("Invalid Unicode escape in an Excel revision cell string.");
            }
            return ExcelCellValue.String(value);
        }

        RequireShape(values[0], Revision + "v");
        string raw = ReadText(values[0]);
        return type switch
        {
            "b" when raw is "0" or "1" => ExcelCellValue.Boolean(raw == "1"),
            null or "n" when raw.Length <= 64 &&
                double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) &&
                double.IsFinite(number) => new(ExcelCellType.Number, raw),
            _ => throw new InvalidDataException("Unsupported Excel revision cell value type.")
        };
    }

    private static XElement ReadXml(OcsLogPart part, CancellationToken ct)
    {
        using var payload = new PartStream(part, ct);
        using var text = new StreamReader(payload, StrictUtf8, detectEncodingFromByteOrderMarks: false, leaveOpen: true);
        var buffer = ArrayPool<char>.Shared.Rent(1024);
        try
        {
            using var reader = XmlReader.Create(text, new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = MaxPartBytes
            });
            XElement? root = null;
            var parents = new Stack<XElement>();
            int nodes = 0;
            while (reader.Read())
            {
                ct.ThrowIfCancellationRequested();
                if (reader.Depth > 8 || ++nodes > MaxXmlNodes || reader.AttributeCount > 24)
                    throw new InvalidDataException("Excel revision log XML exceeds its structure limits.");
                switch (reader.NodeType)
                {
                    case XmlNodeType.XmlDeclaration:
                        if (reader.GetAttribute("encoding") is { } encoding &&
                            !encoding.Equals("UTF-8", StringComparison.OrdinalIgnoreCase))
                            throw new InvalidDataException("Excel revision log XML must use UTF-8.");
                        break;
                    case XmlNodeType.Element:
                        var element = new XElement(ReadName(reader));
                        bool empty = reader.IsEmptyElement;
                        while (reader.MoveToNextAttribute())
                        {
                            if (reader.NamespaceURI != XNamespace.Xmlns.NamespaceName)
                                element.Add(new XAttribute(ReadName(reader), ReadValue(reader, buffer, 1024)));
                        }
                        reader.MoveToElement();
                        if (parents.TryPeek(out var parent))
                            parent.Add(element);
                        else
                            root = element;
                        if (!empty)
                            parents.Push(element);
                        break;
                    case XmlNodeType.EndElement:
                        parents.Pop();
                        break;
                    case XmlNodeType.Text:
                    case XmlNodeType.Whitespace:
                    case XmlNodeType.SignificantWhitespace:
                        if (parents.TryPeek(out var container))
                            container.Add(new XText(ReadValue(reader, buffer, MaxCellText)));
                        break;
                    default:
                        throw new InvalidDataException("Unsupported Excel revision log XML.");
                }
            }
            return root ?? throw new InvalidDataException("Missing Excel revision log XML root.");
        }
        catch (Exception ex) when (ex is XmlException or DecoderFallbackException)
        {
            // XML parser exceptions can include input text.
            throw new InvalidDataException("Invalid Excel revision log XML.");
        }
        finally
        {
            ArrayPool<char>.Shared.Return(buffer, clearArray: true);
        }
    }

    private static XName ReadName(XmlReader reader)
    {
        if (reader.LocalName.Length > 64 || reader.NamespaceURI.Length > 256)
            throw new InvalidDataException("Excel revision log XML name exceeds its limit.");
        return XName.Get(reader.LocalName, reader.NamespaceURI);
    }

    private static string ReadValue(XmlReader reader, char[] buffer, int limit)
    {
        int count = reader.ReadValueChunk(buffer, 0, buffer.Length);
        if (count > limit)
            throw new InvalidDataException("Excel revision log XML value exceeds its limit.");
        string first = new(buffer, 0, count);
        count = reader.ReadValueChunk(buffer, 0, buffer.Length);
        if (count == 0)
            return first;
        var value = new StringBuilder(first);
        do
        {
            if (count > limit - value.Length)
                throw new InvalidDataException("Excel revision log XML value exceeds its limit.");
            value.Append(buffer, 0, count);
            count = reader.ReadValueChunk(buffer, 0, buffer.Length);
        } while (count != 0);
        return value.ToString();
    }

    private sealed class PartStream : Stream
    {
        private readonly Stream source;
        private readonly OfficePackageValidation.BoundedSubStream bounded;
        private readonly Stream payload;
        private readonly OcsZipAttributes attributes;
        private readonly CancellationToken cancellation;
        private readonly Crc32 crc = new();
        private int expanded;
        private bool verified;

        internal PartStream(OcsLogPart part, CancellationToken ct)
        {
            ct.ThrowIfCancellationRequested();
            cancellation = ct;
            attributes = part.Attributes;
            if (attributes.Method is not (0 or 8) || attributes.CompressedBytes > MaxPartBytes ||
                attributes.UncompressedBytes > MaxPartBytes ||
                (attributes.Method == 0 && attributes.CompressedBytes != attributes.UncompressedBytes))
                throw new InvalidDataException("Invalid Excel revision ZIP member attributes.");

            source = part.OpenRead();
            try
            {
                if (!source.CanSeek || !source.CanRead || source.Length - source.Position != attributes.CompressedBytes)
                    throw new InvalidDataException("Excel revision ZIP member compressed length mismatch.");
                bounded = new(source, source.Position, attributes.CompressedBytes, requireDeflateEnd: attributes.Method == 8);
                payload = attributes.Method == 8 ? new DeflateStream(bounded, CompressionMode.Decompress, leaveOpen: true) : bounded;
            }
            catch
            {
                source.Dispose();
                throw;
            }
        }

        public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));

        public override int Read(Span<byte> buffer)
        {
            cancellation.ThrowIfCancellationRequested();
            if (verified || buffer.IsEmpty)
                return 0;
            int remaining = (int)attributes.UncompressedBytes - expanded;
            if (remaining > 0)
            {
                int count = payload.Read(buffer[..Math.Min(buffer.Length, remaining)]);
                if (count == 0)
                    throw new InvalidDataException("Excel revision ZIP member expanded length mismatch.");
                crc.Append(buffer[..count]);
                expanded += count;
                return count;
            }
            if (payload.ReadByte() != -1 || bounded.Position != bounded.Length)
                throw new InvalidDataException("Excel revision ZIP member length mismatch.");
            if (crc.GetCurrentHashAsUInt32() != attributes.Crc32)
                throw new InvalidDataException("Excel revision ZIP member CRC-32 mismatch.");
            verified = true;
            return 0;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                payload.Dispose();
                source.Dispose();
            }
            base.Dispose(disposing);
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => attributes.UncompressedBytes;
        public override long Position { get => expanded; set => throw new NotSupportedException(); }
        public override void Flush() => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    private static IEnumerable<XElement> Children(XElement element)
    {
        foreach (var node in element.Nodes())
        {
            if (node is XElement child)
                yield return child;
            else if (node is not XText text || text.Value.AsSpan().IndexOfAnyExcept(" \t\r\n") >= 0)
                throw new InvalidDataException("Unexpected text in Excel revision log.");
        }
    }

    private static string ReadText(XElement element)
    {
        return element.FirstNode switch
        {
            null => "",
            XText { NextNode: null } text => text.Value,
            _ => throw new InvalidDataException("Unexpected markup in an Excel revision cell value.")
        };
    }

    private static void RequireEmpty(XElement element)
    {
        if (Children(element).Any())
            throw new InvalidDataException("Unexpected Excel revision log element content.");
    }

    private static void RequireShape(XElement element, XName name, params XName[] attributes)
    {
        if (element.Name != name || element.Attributes().Any(attribute => !attributes.Contains(attribute.Name)))
            throw new InvalidDataException("Unsupported Excel revision log XML shape.");
    }

    private static string Required(XElement element, XName name) =>
        (string?)element.Attribute(name) is { Length: > 0 } value ? value
            : throw new InvalidDataException("Missing Excel revision log attribute.");

    private static long ReadRevision(XElement element, XName name, bool allowZero = false) =>
        long.TryParse(Required(element, name), NumberStyles.None, CultureInfo.InvariantCulture, out long value) &&
        value >= (allowZero ? 0 : 1) ? value : throw new InvalidDataException("Invalid Excel revision number.");

    private static Guid ReadGuid(XElement element, XName name, bool allowEmpty = false) =>
        Guid.TryParseExact(Required(element, name), "B", out var value) && (allowEmpty || value != Guid.Empty)
            ? value : throw new InvalidDataException("Invalid Excel revision GUID.");
}
