using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using CellBridge.FssHttpB.OfficeCollaboration;
using static CellBridge.AspNetCore.OcsExcelWorkbookEdit;

namespace CellBridge.AspNetCore;

// Excel consumes these entries in the OCS dictionary. They are never added to
// the downloaded workbook, a notification, or another document's room.
internal sealed class OcsExcelRevisionParts : IDisposable
{
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace Content = "http://schemas.openxmlformats.org/package/2006/content-types";
    private const string Index = OcsRevisionMetadata.IndexPath;
    private const string Types = "alt/[Content_Types].xml";
    private const string Links = "alt/xl/revisionEx/_rels/revIndex.xml.rels";
    private const string StreamRelationship = "http://schemas.microsoft.com/office/2014/relationships/revStream";
    private const string StreamContentType = "application/vnd.ms-excel.revexstream+xml";
    internal const int MaxStreams = 128;

    internal Dictionary<string, OcsStoredPart> Entries { get; } = new(StringComparer.Ordinal);
    internal long Last { get; private set; }
    internal long Saved { get; private set; }

    internal static OcsExcelRevisionParts? Create(OcsExcelWorkbookEdit edit, OcsRoom room, OcsBlobBudget budget,
        DateTimeOffset now, CancellationToken ct)
    {
        var result = new OcsExcelRevisionParts();
        try
        {
            if (result.Append(edit, room, budget, now, ct)) return result;
        }
        catch
        {
            result.Dispose();
            throw;
        }
        result.Dispose();
        return null;
    }

    private bool Append(OcsExcelWorkbookEdit edit, OcsRoom room, OcsBlobBudget budget, DateTimeOffset now,
        CancellationToken ct)
    {
        XElement index, types, links;
        int number;
        if (room.Alternate.Count == 0)
        {
            if (edit.Previous is not { } initial || initial.SavedRevision >= int.MaxValue) return false;
            Saved = Last = initial.SavedRevision;
            number = 1;
            index = new(Xr + "revHdrs", new XAttribute(XNamespace.Xmlns + "r", R),
                new XAttribute("minRev", Last + 1), new XAttribute("docId", initial.DocumentId),
                new XAttribute("endpointId", Id(Guid.NewGuid())), new XAttribute("savedRev", Saved));
            types = new(Content + "Types",
                Default("rels", "application/vnd.openxmlformats-package.relationships+xml"),
                Default("xml", "application/xml"),
                Override("workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"),
                Override("revisionEx/revIndex.xml", "application/vnd.ms-excel.revexindex+xml"));
            links = new(Relationships + "Relationships");
            Write("alt/_rels/.rels", new(Relationships + "Relationships",
                Link("rId1", R.NamespaceName + "/officeDocument", "xl/workbook.xml")), budget);
            Write("alt/xl/_rels/workbook.xml.rels", new(Relationships + "Relationships",
                Link("rId1", "http://schemas.microsoft.com/office/2014/relationships/revIndex", "revisionEx/revIndex.xml")), budget);
            // The alternate package has a deflated empty workbook part.
            using var empty = new OcsPartBuffer(budget);
            empty.Write([3, 0]);
            var packed = empty.Finish();
            Entries.Add("alt/xl/workbook.xml",
                new(new(packed.Blob.Id, 2, new OcsZipAttributes(8, 0, 0, 2).Encode()), packed.Blob, 0));
        }
        else
        {
            // Append a new stream. Never reserialize another participant's edits.
            if (Read(room, Index, ct) is not { } existing || existing.Name != Xr + "revHdrs" ||
                Read(room, Types, ct) is not { } manifest || manifest.Name != Content + "Types" ||
                Read(room, Links, ct) is not { } relationships || relationships.Name != Relationships + "Relationships" ||
                !Number(existing, "maxRev", out long max) || !Number(existing, "savedRev", out long saved) ||
                max < saved || (string?)existing.Attribute("docId") is not { Length: > 0 and <= 128 } document ||
                edit.Previous is { } prior && (document != prior.DocumentId || prior.SavedRevision != max || saved != max) ||
                !ValidStreams(room, existing, manifest, relationships, max))
                return false;
            index = existing;
            types = manifest;
            links = relationships;
            Last = max;
            Saved = saved;
            number = links.Elements().Count() + 1;
        }

        string link = "rId" + number.ToString(CultureInfo.InvariantCulture);
        string name = "revStream" + number.ToString(CultureInfo.InvariantCulture) + ".xml";
        string path = "xl/revisionEx/" + name;
        if (room.Alternate.ContainsKey("alt/" + path) ||
            links.Elements().Any(e => (string?)e.Attribute("Id") == link || (string?)e.Attribute("Target") == name) ||
            types.Elements().Any(e => (string?)e.Attribute("PartName") == "/" + path)) return false;
        links.Add(Link(link, StreamRelationship, name));
        types.Add(Override("revisionEx/" + name, StreamContentType));

        var stream = new XElement(Xr + "revStream", new XAttribute(XNamespace.Xmlns + "x", X));
        var timestamp = now.UtcDateTime.ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture);
        long first = Last + 1;
        string? firstId = null, lastId = null;
        foreach (var sheet in edit.Sheets)
        foreach (var cell in sheet.Cells)
        {
            ct.ThrowIfCancellationRequested();
            if (Last >= int.MaxValue) return false;
            lastId = Id(Guid.NewGuid());
            firstId ??= lastId;
            stream.Add(new XElement(Xr + "xrr", new XAttribute("rev", ++Last), new XAttribute("uid", lastId),
                new XAttribute("sh", Id(sheet.Id)), new XAttribute("genVer", 47), new XAttribute("genBld", 0),
                new XAttribute("time", timestamp),
                new XElement(Xr + "c", new XAttribute("r", cell.Address), Value(cell))));
        }
        if (firstId is null || lastId is null) return false;
        // savedRev describes Excel's last native save pointer. Moving it here
        // makes Excel interpret the incoming delta as a restored version.
        index.SetAttributeValue("maxRev", Last);
        index.Add(new XElement(Xr + "hdr", new XAttribute(R + "id", link), new XAttribute("minRev", first),
            new XAttribute("maxRev", Last), new XAttribute("time", timestamp), new XAttribute("flags", 0),
            new XAttribute("minRevUid", firstId), new XAttribute("maxRevUid", lastId)));
        Write(Types, types, budget);
        Write(Links, links, budget);
        Write(Index, index, budget);
        Write("alt/" + path, stream, budget);
        return true;
    }

    // Reuse only a complete native stream directory. An OCS caller may upload
    // alternate parts independently or use another layout. Leave those alone.
    private static bool ValidStreams(OcsRoom room, XElement index, XElement types, XElement links, long last)
    {
        if (!Number(index, "minRev", out var next) || next < 1 ||
            !Guid.TryParse((string?)index.Attribute("endpointId"), out var endpoint) || endpoint == Guid.Empty ||
            !room.Alternate.ContainsKey("alt/_rels/.rels") || !room.Alternate.ContainsKey("alt/xl/_rels/workbook.xml.rels") ||
            !room.Alternate.ContainsKey("alt/xl/workbook.xml")) return false;

        var streams = new HashSet<string>(StringComparer.Ordinal);
        foreach (var type in types.Elements())
        {
            if (type.HasElements) return false;
            if (type.Name != Content + "Override" || (string?)type.Attribute("ContentType") != StreamContentType) continue;
            if ((string?)type.Attribute("PartName") is not { } part || !streams.Add(part) || streams.Count >= MaxStreams)
                return false;
        }

        // Desktop Excel can reorder existing relationships when it saves.
        // Match the index by relationship ID, never by position in the XML.
        var targets = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var link in links.Elements())
        {
            if (link.Name != Relationships + "Relationship" || link.HasElements ||
                (string?)link.Attribute("Type") != StreamRelationship ||
                (string?)link.Attribute("TargetMode") is not (null or "Internal") ||
                (string?)link.Attribute("Id") is not { } id || (string?)link.Attribute("Target") is not { } target ||
                !targets.TryAdd(id, target) || targets.Count >= MaxStreams) return false;
        }
        int count = 0;
        foreach (var header in index.Elements())
        {
            if (++count >= MaxStreams) return false;
            string suffix = count.ToString(CultureInfo.InvariantCulture);
            string name = "revStream" + suffix + ".xml";
            string key = "/xl/revisionEx/" + name;
            if (header.Name != Xr + "hdr" || header.HasElements ||
                (string?)header.Attribute(R + "id") is not { } id || !targets.Remove(id, out var target) || target != name ||
                !Number(header, "minRev", out long min) || min != next ||
                !Number(header, "maxRev", out long max) || max < min ||
                !streams.Remove(key) || !room.Alternate.ContainsKey("alt" + key)) return false;
            next = max + 1;
        }
        return count != 0 && targets.Count == 0 && streams.Count == 0 && next == last + 1;
    }

    private static XElement Value(OcsExcelCellChange cell) => cell.Type switch
    {
        "inlineStr" => new(Xr + "c", new XAttribute("t", "inlineStr"), new XElement(Xr + "is",
            new XElement(X + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), cell.Value))),
        "n" => new(Xr + "c", new XElement(Xr + "v", cell.Value)),
        "b" => new(Xr + "c", new XAttribute("t", "b"), new XElement(Xr + "v", cell.Value)),
        "blank" => new(Xr + "c"),
        _ => throw new OcsUnsupportedException(),
    };

    private static string Id(Guid id) => id.ToString("B").ToUpperInvariant();
    private static bool Number(XElement element, string attribute, out long value) =>
        long.TryParse((string?)element.Attribute(attribute), NumberStyles.None, CultureInfo.InvariantCulture, out value)
            && value is >= 0 and < int.MaxValue;
    private static XElement Default(string extension, string type) =>
        new(Content + "Default", new XAttribute("Extension", extension), new XAttribute("ContentType", type));
    private static XElement Override(string name, string type) =>
        new(Content + "Override", new XAttribute("PartName", "/xl/" + name), new XAttribute("ContentType", type));
    private static XElement Link(string id, string type, string target) =>
        new(Relationships + "Relationship", new XAttribute("Id", id), new XAttribute("Type", type), new XAttribute("Target", target));

    private static XElement? Read(OcsRoom room, string name, CancellationToken ct)
    {
        if (!room.Alternate.TryGetValue(name, out var part)) return null;
        using var input = OcsPartBuffer.Open(part, ct);
        using var reader = XmlReader.Create(input, new()
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = OcsPartBuffer.Limit,
        });
        return XElement.Load(reader);
    }

    private void Write(string name, XElement xml, OcsBlobBudget budget)
    {
        using var output = new OcsPartBuffer(budget);
        using (var writer = XmlWriter.Create(output, new() { Encoding = new UTF8Encoding(false), NewLineHandling = NewLineHandling.Entitize }))
            xml.Save(writer);
        Entries.Add(name, output.Finish());
    }

    public void Dispose()
    {
        foreach (var entry in Entries.Values) entry.Blob.Dispose();
        Entries.Clear();
    }
}
