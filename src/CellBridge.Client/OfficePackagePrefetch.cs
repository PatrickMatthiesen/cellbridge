using System.Buffers.Binary;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using CellBridge.AspNetCore;
using CellBridge.Client.Excel;
using CellBridge.Client.PowerPoint;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Client;

/// <summary>Warms the shared chunk cache before synchronous Office ZIP readers open a validated package.</summary>
internal static class OfficePackagePrefetch
{
    private const int MinimumTailLength = 22;
    private const long MaxPrefetchBytes = 4L * 1024 * 1024;
    private const int MaxMetadataBytes = 256 * 1024;
    private static readonly XNamespace PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace Presentation = "http://schemas.openxmlformats.org/presentationml/2006/main";

    // A worksheet operation must keep unrelated worksheets cold. Use the same
    // workbook discovery and target resolution as the editor, including relocated parts.
    internal static async ValueTask WarmWorkbookOperationAsync(ChunkMapStream stream, ExcelDocumentCommand command,
        CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (stream.ZipIndex is not { } zip || stream.Position != 0) return;
        using var view = stream.CreateIndependentView();
        var plan = new WarmPlan(view);
        var parts = new OperationParts(view, zip);
        try
        {
            if (parts.FindMetadata(ExcelWorkbookPart.RootRelationships) is not { } root ||
                parts.FindMetadata(ExcelWorkbookPart.ContentTypes) is not { } types ||
                !await WarmIndexedPartsAsync(view, plan, zip, [root, types], ct, requireAll: true).ConfigureAwait(false))
                return;
            var workbook = ExcelWorkbookPart.Find(path => parts.OpenXml(
                path == ExcelWorkbookPart.RootRelationships ? root : types), ct).Path;
            var main = parts.IncludeMetadata(plan, workbook);
            var rels = parts.IncludeMetadata(plan, RelationshipsPath(workbook));
            await plan.WarmAsync(ct).ConfigureAwait(false);
            if (main is null || rels is null ||
                command.Operation is ExcelDocumentOperation.ListSheets or ExcelDocumentOperation.AddSheet)
                return;

            HashSet<uint> sheets = command.Sheets is { } edits
                ? edits.OfType<ExcelSheetEdits>().Select(edit => edit.SheetId).ToHashSet()
                : command.SheetId is { } sheetId ? [sheetId] : new HashSet<uint>();
            using var mainXml = parts.OpenXml(main);
            XNamespace spreadsheet = ExcelWorkbookPart.WorkbookNamespace;
            var selected = XElement.Load(mainXml).Element(spreadsheet + "sheets")?.Elements(spreadsheet + "sheet")
                .Where(sheet => uint.TryParse((string?)sheet.Attribute("sheetId"), out uint id) && sheets.Contains(id))
                .Select(sheet => (string?)sheet.Attribute(OfficeRelationships + "id"))
                .OfType<string>()
                .ToHashSet(StringComparer.Ordinal) ?? [];
            if (selected.Count == 0) return;

            using var relsXml = parts.OpenXml(rels);
            foreach (var relationship in XElement.Load(relsXml).Elements(PackageRelationships + "Relationship"))
            {
                ct.ThrowIfCancellationRequested();
                string? type = (string?)relationship.Attribute("Type");
                bool worksheet = type == OfficeRelationships.NamespaceName + "/worksheet" &&
                    (string?)relationship.Attribute("Id") is { } id && selected.Contains(id);
                bool workbookDependency = type == OfficeRelationships.NamespaceName + "/styles" ||
                    type == OfficeRelationships.NamespaceName + "/sharedStrings" || type == OfficeRelationships.NamespaceName + "/theme";
                if ((!worksheet && !workbookDependency) || (string?)relationship.Attribute("Target") is not { } target)
                    continue;

                string path = ExcelWorkbookPart.ResolvePart(workbook, target,
                    (string?)relationship.Attribute("TargetMode"), requirePackageTarget: true);
                parts.IncludePart(plan, path);
                if (worksheet && command.IsWrite)
                    parts.IncludePart(plan, RelationshipsPath(path));
            }
            await plan.WarmAsync(ct).ConfigureAwait(false);
        }
        catch (Exception error) when (error is InvalidDataException or XmlException)
        {
            // The editor reports unsupported package metadata with its usual operation result.
        }
    }

    private static string RelationshipsPath(string part)
    {
        int separator = part.LastIndexOf('/') + 1;
        return part[..separator] + "_rels/" + part[separator..] + ".rels";
    }

    internal static async ValueTask WarmPresentationOperationAsync(ChunkMapStream stream, PowerPointDocumentCommand command,
        CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (command.Operation is not (PowerPointDocumentOperation.ListSlides or PowerPointDocumentOperation.ReadSlide or
            PowerPointDocumentOperation.SetShapeText))
        {
            await WarmAsync(stream, ct).ConfigureAwait(false);
            return;
        }
        if (stream.ZipIndex is not { } zip || stream.Position != 0) return;
        using var view = stream.CreateIndependentView();
        var plan = new WarmPlan(view);
        var parts = new OperationParts(view, zip);
        try
        {
            if (parts.FindMetadata(ExcelWorkbookPart.RootRelationships) is not { } root ||
                parts.Find(ExcelWorkbookPart.ContentTypes) is not { } types ||
                !await WarmIndexedPartsAsync(view, plan, zip, [root, types], ct, requireAll: true).ConfigureAwait(false))
                return;
            var mainPath = RelatedPart(parts.ReadMetadata(root), "", "officeDocument");
            if (mainPath is null) return;
            var mainEntry = parts.IncludeMetadata(plan, mainPath);
            var relsEntry = parts.IncludeMetadata(plan, RelationshipsPath(mainPath));
            await plan.WarmAsync(ct).ConfigureAwait(false);
            var main = parts.ReadMetadata(mainEntry);
            var rels = parts.ReadMetadata(relsEntry);
            if (RelatedPart(rels, mainPath, "presProps") is { } properties)
                parts.IncludePart(plan, properties);

            var notesSources = new List<(string Slide, ValidatedZipEntry Relationships)>();
            var slideList = main?.Element(Presentation + "sldIdLst")?.Elements(Presentation + "sldId") ?? [];
            foreach (var slide in slideList)
            {
                ct.ThrowIfCancellationRequested();
                if (command.SlideId is { } slideId &&
                    (!uint.TryParse((string?)slide.Attribute("id"), out uint id) || id != slideId))
                    continue;
                if ((string?)slide.Attribute(OfficeRelationships + "id") is not { } relationshipId ||
                    RelatedPart(rels, mainPath, "slide", relationshipId) is not { } slidePath)
                    continue;

                parts.IncludePart(plan, slidePath);
                if (command.Operation != PowerPointDocumentOperation.SetShapeText &&
                    parts.IncludeMetadata(plan, RelationshipsPath(slidePath)) is { } slideRels)
                    notesSources.Add((slidePath, slideRels));
            }
            await plan.WarmAsync(ct).ConfigureAwait(false);

            foreach (var (slidePath, slideRels) in notesSources)
            {
                ct.ThrowIfCancellationRequested();
                if (RelatedPart(parts.ReadMetadata(slideRels), slidePath, "notesSlide") is not { } notes) continue;
                parts.IncludePart(plan, notes);
                parts.IncludePart(plan, RelationshipsPath(notes));
            }
            await plan.WarmAsync(ct).ConfigureAwait(false);
        }
        catch (Exception error) when (error is InvalidDataException or XmlException)
        {
            // The editor reports unsupported package metadata with its usual operation result.
        }

        static string? RelatedPart(XElement? relationships, string source, string type, string? id = null)
        {
            var relationship = relationships?.Elements(PackageRelationships + "Relationship").FirstOrDefault(candidate =>
                (string?)candidate.Attribute("Type") == OfficeRelationships.NamespaceName + "/" + type &&
                (id is null || (string?)candidate.Attribute("Id") == id));
            if ((string?)relationship?.Attribute("Target") is not { } target ||
                (string?)relationship.Attribute("TargetMode") is not (null or "Internal")) return null;
            return ExcelWorkbookPart.ResolvePart(source, target, targetMode: null, requirePackageTarget: false);
        }
    }

    internal static ValueTask WarmAsync(Stream stream, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        return stream switch
        {
            ChunkMapStream indexed => WarmAsync(indexed, cancellationToken),
            CompositePackageStream edit => WarmCompositeAsync(edit, cancellationToken),
            _ => ValueTask.CompletedTask,
        };
    }

    internal static async ValueTask WarmAsync(ChunkMapStream stream, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (stream.ZipIndex is not { } zip || stream.Position != 0) return;

        using var view = stream.CreateIndependentView();
        await WarmIndexedPartsAsync(view, new WarmPlan(view), zip, zip.Entries.Where(IsXmlPart), cancellationToken)
            .ConfigureAwait(false);
    }

    private static async ValueTask WarmCompositeAsync(CompositePackageStream edit, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (edit.Position != 0) return;
        using var view = edit.CreateIndependentView();
        var plan = new WarmPlan(view.ParentStream);
        if (!await IncludeDirectoryAsync(view, plan, view.TailProbeLength, ct).ConfigureAwait(false)) return;
        IncludeEditEdges(view, plan, ct);
        if (view.ProjectedEntries is { } entries)
            plan.IncludeParts(entries.Values.Where(IsXmlPart).OrderBy(entry => entry.LocalHeaderOffset), ct);
        await plan.WarmAsync(ct).ConfigureAwait(false);
    }

    internal static async ValueTask WarmEditEdgesAsync(CompositePackageStream edit, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        using var view = edit.ParentStream.CreateIndependentView();
        var plan = new WarmPlan(view);
        IncludeEditEdges(edit, plan, ct);
        await plan.WarmAsync(ct).ConfigureAwait(false);
    }

    private static void IncludeEditEdges(CompositePackageStream edit, WarmPlan plan, CancellationToken ct)
    {
        var map = edit.ParentChunkMap;
        foreach (var segment in edit.Segments)
        {
            ct.ThrowIfCancellationRequested();
            if (!segment.IsSource) continue;
            long end = segment.SourceOffset + segment.Length;
            int index = map.FindSliceIndex(segment.SourceOffset);
            while (index < map.Slices.Length && map.Slices[index].StartOffset < end)
            {
                var slice = map.Slices[index++];
                long sliceEnd = slice.StartOffset + slice.Length;
                if (slice.StartOffset >= segment.SourceOffset && sliceEnd <= end &&
                    slice.LeafNodeObjectId is not null && slice.LeafNodeGroupElement is not null)
                    continue;

                long start = Math.Max(slice.StartOffset, segment.SourceOffset);
                long limit = Math.Min(sliceEnd, end);
                plan.TryInclude(start, limit - start);
            }
        }
    }

    private static async ValueTask<bool> WarmIndexedPartsAsync(ChunkMapStream view, WarmPlan plan,
        ValidatedZipIndex zip, IEnumerable<ValidatedZipEntry> entries, CancellationToken ct, bool requireAll = false)
    {
        var tail = view.ChunkMap.Slices[^1];
        var lastEntry = zip.Entries[^1];
        // The directory follows the last local record. Reserve its only possible
        // slice first so XML cannot consume the directory's cache budget.
        bool fitsInTail = tail.Length >= MinimumTailLength &&
            lastEntry.LocalHeaderOffset + lastEntry.LocalRecordLength >= tail.StartOffset;
        bool partsReady = true;
        if (fitsInTail)
        {
            if (!plan.TryInclude(view.Length - MinimumTailLength, MinimumTailLength)) return false;
            partsReady = plan.IncludeParts(entries, ct, requireAll);
        }
        if (!await IncludeDirectoryAsync(view, plan, tail.Length, ct).ConfigureAwait(false)) return false;
        if (!fitsInTail) partsReady = plan.IncludeParts(entries, ct, requireAll);
        await plan.WarmAsync(ct).ConfigureAwait(false);
        return partsReady;
    }

    private static async ValueTask<bool> IncludeDirectoryAsync(Stream view, WarmPlan plan, int lastLeafLength, CancellationToken ct)
    {
        // Match RawOfficeZip's small first probe. A maximum-sized ZIP tail probe can overlap media.
        int maxTail = (int)Math.Min(view.Length, MinimumTailLength + ushort.MaxValue);
        int tailLength = Math.Min(MinimumTailLength, maxTail);
        while (tailLength >= MinimumTailLength)
        {
            long tailStart = view.Length - tailLength;
            if (!TryInclude(tailStart, tailLength)) return false;
            await plan.WarmAsync(ct).ConfigureAwait(false);
            byte[] tail = new byte[tailLength];
            view.Position = tailStart;
            await view.ReadExactlyAsync(tail, ct).ConfigureAwait(false);
            int end = OfficePackageValidation.FindEnd(tail);
            if (end >= 0)
            {
                long directory = BinaryPrimitives.ReadUInt32LittleEndian(tail.AsSpan(end + 16));
                uint size = BinaryPrimitives.ReadUInt32LittleEndian(tail.AsSpan(end + 12));
                ushort count = BinaryPrimitives.ReadUInt16LittleEndian(tail.AsSpan(end + 10));
                if (BinaryPrimitives.ReadUInt32LittleEndian(tail.AsSpan(end + 4)) != 0 || count == ushort.MaxValue ||
                    count != BinaryPrimitives.ReadUInt16LittleEndian(tail.AsSpan(end + 8)) ||
                    directory + size != tailStart + end)
                    return false;

                return TryInclude(directory, view.Length - directory);
            }
            if (tailLength == maxTail) break;
            tailLength = lastLeafLength > tailLength ? Math.Min(lastLeafLength, maxTail) : maxTail;
        }
        return false;

        bool TryInclude(long offset, long length) => view is CompositePackageStream edit
            ? plan.TryInclude(edit.ParentRanges(offset, length))
            : plan.TryInclude(offset, length);
    }

    private static bool IsXmlPart(ValidatedZipEntry entry)
    {
        var name = entry.FullName;
        return entry.Image is null && (name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) ||
            name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) &&
            !name.Contains("/media/", StringComparison.OrdinalIgnoreCase) &&
            !name.Contains("/embeddings/", StringComparison.OrdinalIgnoreCase);
    }

    private sealed class OperationParts(ChunkMapStream view, ValidatedZipIndex zip)
    {
        private readonly Dictionary<string, ValidatedZipEntry> _entries =
            zip.Entries.ToDictionary(entry => entry.FullName, StringComparer.OrdinalIgnoreCase);

        internal ValidatedZipEntry? Find(string path) => _entries.GetValueOrDefault(path);

        internal ValidatedZipEntry? FindMetadata(string path) =>
            Find(path) is { UncompressedBytes: > 0 and <= MaxMetadataBytes } entry ? entry : null;

        internal ValidatedZipEntry? IncludeMetadata(WarmPlan plan, string path) =>
            FindMetadata(path) is { } entry && plan.TryInclude(entry) ? entry : null;

        internal void IncludePart(WarmPlan plan, string path)
        {
            if (Find(path) is { } entry)
                plan.TryInclude(entry);
        }

        internal XElement? ReadMetadata(ValidatedZipEntry? entry)
        {
            if (entry is null) return null;
            using var reader = OpenXml(entry);
            return XElement.Load(reader);
        }

        internal XmlReader OpenXml(ValidatedZipEntry entry)
        {
            Stream payload = new OfficePackageValidation.BoundedSubStream(view,
                entry.LocalHeaderOffset + entry.LocalHeaderLength, entry.CompressedSize);
            if (entry.CompressionMethod == 8) payload = new DeflateStream(payload, CompressionMode.Decompress);
            return XmlReader.Create(payload, new XmlReaderSettings
            {
                CloseInput = true,
                DtdProcessing = DtdProcessing.Prohibit,
                MaxCharactersInDocument = entry.UncompressedBytes,
            });
        }
    }

    private sealed class WarmPlan(ChunkMapStream stream)
    {
        private readonly HashSet<string> _reserved = new(StringComparer.Ordinal);
        private readonly List<(long Offset, long Length)> _pending = [];
        private long _remaining = Math.Min(stream.CacheBudgetBytes, MaxPrefetchBytes);

        internal bool IncludeParts(IEnumerable<ValidatedZipEntry> entries, CancellationToken ct, bool requireAll = false)
        {
            foreach (var entry in entries)
            {
                ct.ThrowIfCancellationRequested();
                if (!TryInclude(entry) && requireAll) return false;
            }
            return true;
        }

        internal bool TryInclude(ValidatedZipEntry entry) => entry.CompressedSize > 0 &&
            TryInclude(entry.LocalHeaderOffset + entry.LocalHeaderLength, entry.CompressedSize);

        internal bool TryInclude(long offset, long length) => TryInclude([(offset, length)]);

        internal bool TryInclude(IEnumerable<(long Offset, long Length)> ranges)
        {
            // Charge distinct physical elements, including framing. Fit the working set into
            // the cache so later warm-up reads do not evict earlier ones on this view.
            var added = new List<string>();
            int pendingStart = _pending.Count;
            long remaining = _remaining;
            var map = stream.ChunkMap;
            foreach (var (offset, length) in ranges)
            {
                if (length <= 0 || offset < 0 || offset > map.TotalLength || length > map.TotalLength - offset)
                    throw new StorageCorruptionException("Invalid ZIP prefetch range.");
                _pending.Add((offset, length));
                for (int index = map.FindSliceIndex(offset); index < map.Slices.Length &&
                    map.Slices[index].StartOffset < offset + length; index++)
                {
                    var handle = map.Slices[index].ElementHandle;
                    if (!_reserved.Add(handle.Key)) continue;
                    added.Add(handle.Key);
                    remaining -= handle.Length;
                    if (remaining >= 0) continue;
                    foreach (var key in added) _reserved.Remove(key);
                    _pending.RemoveRange(pendingStart, _pending.Count - pendingStart);
                    return false;
                }
            }
            _remaining = remaining;
            return true;
        }

        internal async ValueTask WarmAsync(CancellationToken ct)
        {
            await stream.WarmRangesAsync(_pending, ct).ConfigureAwait(false);
            _pending.Clear();
        }
    }
}
