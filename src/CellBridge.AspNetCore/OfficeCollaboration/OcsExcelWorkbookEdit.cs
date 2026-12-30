using System.Globalization;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using CellBridge.Storage;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

// This describes only values we can prove were changed in the validated file graph.
// Never accept a second description of the edit from the caller.
internal sealed record OcsExcelWorkbookEdit(OcsExcelWorkbookEdit.Baseline? Previous,
    IReadOnlyList<OcsExcelWorkbookEdit.Sheet> Sheets)
{
    internal sealed record Baseline(string DocumentId, long SavedRevision);
    internal sealed record Sheet(Guid Id, IReadOnlyList<OcsExcelCellChange> Cells);
    internal static readonly XNamespace X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    internal static readonly XNamespace Xr = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string Workbook = "xl/workbook.xml";
    private const string WorkbookLinks = "xl/_rels/workbook.xml.rels";

    private const int MaxParts = 10;
    private const int MaxCells = 128;
    private const int MaxXmlBytes = 4 * 1024 * 1024;

    internal static async ValueTask<OcsExcelWorkbookEdit?> ReadAsync(StorageProvider provider, DocumentHead head,
        ValidatedZipIndex previous, ValidatedZipIndex candidate, Func<ChunkMapStream> openWorkbook, CancellationToken ct)
    {
        if (previous.Entries.Length != candidate.Entries.Length ||
            candidate.Entries.Length > OfficePackageValidation.MaxCollaborationEntries ||
            previous.MacroPackage is not null || candidate.MacroPackage is not null)
            return null;

        var byName = previous.Entries.ToDictionary(e => e.FullName, StringComparer.Ordinal);
        var changed = new List<(ValidatedZipEntry Old, ValidatedZipEntry New)>();
        long remaining = MaxXmlBytes;
        foreach (var entry in candidate.Entries)
        {
            if (!byName.TryGetValue(entry.FullName, out var old)) return null;
            if (old.UncompressedSha256 == entry.UncompressedSha256) continue;
            if (changed.Count == MaxParts ||
                entry.FullName is not (Workbook or "xl/sharedStrings.xml") && !IsWorksheet(entry.FullName) ||
                old.CompressedSize > MaxXmlBytes || entry.CompressedSize > MaxXmlBytes ||
                old.UncompressedBytes > remaining || entry.UncompressedBytes > remaining - old.UncompressedBytes)
                return null;
            remaining -= old.UncompressedBytes + entry.UncompressedBytes;
            changed.Add((old, entry));
        }
        if (!changed.Any(pair => IsWorksheet(pair.New.FullName))) return null;

        // A ZIP can contain unused sheets, including a copy of a visible sheet
        // with the same UID. Check the original workbook's actual relationships.
        // Both relationship parts must have unchanged digests above.
        var ranges = changed.Select(pair => OcsPackage.PayloadRange(pair.Old)).ToList();
        foreach (var name in new[] { ExcelWorkbookPart.RootRelationships, Workbook, WorkbookLinks })
        {
            if (!byName.TryGetValue(name, out var entry)) return null;
            if (changed.Any(pair => pair.Old.FullName == name)) continue;
            if (entry.CompressedSize > MaxXmlBytes || entry.UncompressedBytes > remaining) return null;
            remaining -= entry.UncompressedBytes;
            ranges.Add(OcsPackage.PayloadRange(entry));
        }
        await using var selection = await provider.OpenSelectedPackageAsync(head, head.Package, ct);
        if (selection is not ChunkMapStream parent) return null;
        using var updated = openWorkbook();
        parent.PlanBatchReads(ranges);
        updated.PlanBatchReads(changed.Select(pair => OcsPackage.PayloadRange(pair.New)).ToArray());
        var root = await ReadPartAsync(parent, byName[ExcelWorkbookPart.RootRelationships], ct);
        var workbook = await ReadPartAsync(parent, byName[Workbook], ct);
        var links = await ReadPartAsync(parent, byName[WorkbookLinks], ct);
        var targets = changed.Where(p => IsWorksheet(p.Old.FullName)).Select(p => p.Old.FullName);
        if (!await HasWorksheetsAsync(root, workbook, links, targets, ct)) return null;
        var sheets = new List<Sheet>();
        int total = 0;
        Baseline? baseline = null;
        foreach (var (oldEntry, newEntry) in changed)
        {
            ct.ThrowIfCancellationRequested();
            var before = oldEntry.FullName == Workbook ? workbook : await ReadPartAsync(parent, oldEntry, ct);
            var after = await ReadPartAsync(updated, newEntry, ct);
            switch (newEntry.FullName)
            {
                case Workbook:
                    if (!SameWorkbook(before, after, out baseline)) return null;
                    break;
                case "xl/sharedStrings.xml":
                    if (!SameStrings(before, after)) return null;
                    break;
                default:
                    if (!Guid.TryParseExact((string?)before.Attribute(Xr + "uid"), "B", out var sheet) ||
                        sheet == Guid.Empty || sheets.Any(s => s.Id == sheet) ||
                        OcsExcelCellChanges.Compare(before, after) is not { } cells ||
                        (total += cells.Count) > MaxCells) return null;
                    if (cells.Count > 0) sheets.Add(new(sheet, cells));
                    break;
            }
        }
        return total == 0 ? null : new(baseline, sheets);
    }

    private static async ValueTask<bool> HasWorksheetsAsync(XElement root, XElement workbook, XElement links,
        IEnumerable<string> changed, CancellationToken ct)
    {
        if (workbook.Name != X + "workbook" || links.Name != Relationships + "Relationships" ||
            workbook.Elements(X + "sheets").ToArray() is not [var sheets]) return false;
        try
        {
            using var reader = root.CreateReader();
            if (await ExcelWorkbookPart.ReadOfficeDocumentTargetAsync(reader, ct) != Workbook) return false;
            var ids = new HashSet<string>(StringComparer.Ordinal);
            foreach (var sheet in sheets.Elements())
                if (sheet.Name != X + "sheet" || (string?)sheet.Attribute(R + "id") is not { Length: > 0 } id ||
                    !ids.Add(id)) return false;
            var paths = new HashSet<string>(StringComparer.Ordinal);
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (var link in links.Elements())
            {
                if (link.Name != Relationships + "Relationship" || (string?)link.Attribute("Id") is not { } id ||
                    !seen.Add(id)) return false;
                if (!ids.Remove(id) || (string?)link.Attribute("Type") != R.NamespaceName + "/worksheet") continue;
                if ((string?)link.Attribute("Target") is not { } target ||
                    !paths.Add(ExcelWorkbookPart.ResolvePart(Workbook, target, (string?)link.Attribute("TargetMode"),
                        requirePackageTarget: true))) return false;
            }
            return ids.Count == 0 && changed.All(paths.Contains);
        }
        catch (InvalidDataException) { return false; }
    }

    private static bool IsWorksheet(string name)
    {
        const string prefix = "xl/worksheets/sheet";
        return name.StartsWith(prefix, StringComparison.Ordinal) && name.EndsWith(".xml", StringComparison.Ordinal) &&
            name.Length > prefix.Length + 4 &&
            uint.TryParse(name.AsSpan(prefix.Length, name.Length - prefix.Length - 4),
                NumberStyles.None, CultureInfo.InvariantCulture, out var number) && number > 0;
    }

    private static async ValueTask<XElement> ReadPartAsync(ChunkMapStream package, ValidatedZipEntry entry,
        CancellationToken ct)
    {
        using var part = OcsPackage.OpenPart(package, entry);
        using var inflated = entry.CompressionMethod == 8 ? new DeflateStream(part, CompressionMode.Decompress) : null;
        using var reader = XmlReader.Create((Stream?)inflated ?? part, new()
        {
            Async = true,
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = MaxXmlBytes,
        });
        var root = await XElement.LoadAsync(reader, LoadOptions.PreserveWhitespace, ct);
        // DeepEquals traverses descendants recursively. Reject unusually deep
        // extension markup before comparing the two trees.
        using var depth = root.CreateReader();
        while (depth.Read())
            if (depth.Depth > 64) throw new OcsUnsupportedException();
        return root;
    }

    // Only the runtime base from Excel and the client's request to recalculate
    // may differ. The client always removes revisionPtr when editing the file.
    private static bool SameWorkbook(XElement before, XElement after, out Baseline? baseline)
    {
        baseline = null;
        if (before.Name != X + "workbook" || after.Element(Xr + "revisionPtr") is not null) return false;
        if (before.Element(Xr + "revisionPtr") is { } pointer)
        {
            if ((string?)pointer.Attribute("documentId") is not { Length: > 0 and <= 128 } id ||
                !long.TryParse((string?)pointer.Attribute("revIDLastSave"), NumberStyles.None,
                    CultureInfo.InvariantCulture, out long saved) || saved < 0) return false;
            baseline = new(id, saved);
            pointer.Remove();
        }
        if (after.Element(X + "calcPr") is { } calculation &&
            (string?)calculation.Attribute("fullCalcOnLoad") is "1" or "true" &&
            (string?)calculation.Attribute("calcCompleted") is "0" or "false")
        {
            var original = before.Element(X + "calcPr");
            foreach (var field in new[] { "fullCalcOnLoad", "calcCompleted" })
                calculation.SetAttributeValue(field, (string?)original?.Attribute(field));
            if (original is null && !calculation.HasAttributes && calculation.IsEmpty) calculation.Remove();
        }
        return XNode.DeepEquals(before, after);
    }

    private static bool SameStrings(XElement before, XElement after)
    {
        if (before.Name != X + "sst") return false;
        foreach (var name in new[] { "count", "uniqueCount" })
        {
            if (after.Attribute(name) is { } count &&
                !uint.TryParse(count.Value, NumberStyles.None, CultureInfo.InvariantCulture, out _)) return false;
            before.Attribute(name)?.Remove();
            after.Attribute(name)?.Remove();
        }
        return XNode.DeepEquals(before, after);
    }
}
