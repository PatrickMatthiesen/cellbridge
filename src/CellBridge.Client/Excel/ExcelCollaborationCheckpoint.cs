using System.Xml;
using System.Xml.Linq;
using CellBridge.Storage.Abstractions;

namespace CellBridge.Client.Excel;

internal static class ExcelCollaborationCheckpoint
{
    private const string WorkbookPart = ExcelPackage.CheckpointWorkbookPart;
    private static readonly string WorkbookRelationships = ExcelPackage.RelationshipsPath(WorkbookPart);
    private static readonly XNamespace PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

    internal static async ValueTask<bool> CanCheckpointAsync(ChunkMapStream parent, Guid sheetUid, CancellationToken ct)
    {
        using var view = parent.CreatePrefetchedView();
        return await VerifyAsync(new(view), sheetUid, null, ct).ConfigureAwait(false);
    }

    // A native save can cover a prefix of the room log. Its workbook pointer identifies
    // that prefix, but only the proposed worksheet can confirm which values will persist.
    internal static async ValueTask<bool> MatchesSaveAsync(CompositePackageStream candidate, Guid sheetUid,
        IEnumerable<ExcelCellEdit> saved, CancellationToken ct)
    {
        using var edit = candidate.CreateIndependentView();
        return await VerifyAsync(new(edit.ParentStream, edit), sheetUid, saved, ct).ConfigureAwait(false);
    }

    private static async ValueTask<bool> VerifyAsync(Source source, Guid sheetUid,
        IEnumerable<ExcelCellEdit>? saved, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        var limits = new ExcelWorkbookLimits();
        if (!HasIndexedPackage(source.Parent, limits))
            return false;

        try
        {
            using var workbook = await OpenWorkbookAsync(source, limits, new PackageMemoryBudget(limits.MaxSessionBytes), ct)
                .ConfigureAwait(false);
            ct.ThrowIfCancellationRequested();
            if (workbook.CollaborationCheckpointSheet() is not { } sheetId ||
                !await workbook.CanCheckpointWorksheetAsync(source, sheetId, sheetUid, ct).ConfigureAwait(false))
                return false;

            ct.ThrowIfCancellationRequested();
            if (saved is null) return true;
            var expected = new Dictionary<CellAddress, ExcelCellValue>();
            foreach (var edit in saved)
            {
                ct.ThrowIfCancellationRequested();
                expected[CellAddress.Parse(edit.Address)] = edit.Value;
            }
            var sheet = workbook.Sheet(sheetId);
            foreach (var (address, value) in expected)
            {
                ct.ThrowIfCancellationRequested();
                if (!ExcelWorksheet.Equivalent(sheet.Value(address), value)) return false;
            }
            return expected.Count != 0;
        }
        catch (Exception error) when (error is InvalidDataException or NotSupportedException || IsUnsupportedContent(error))
        {
            ct.ThrowIfCancellationRequested();
            return false;
        }
    }

    internal static async ValueTask<CompositePackageStream?> CreateAsync(ChunkMapStream parent,
        IReadOnlyList<(Guid SheetUid, ExcelCellEdit Edit)> edits, string documentId, long savedRevision,
        Guid revisionId, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        var limits = new ExcelWorkbookLimits();
        if (!HasIndexedPackage(parent, limits) ||
            edits.Count == 0 || edits.Count > limits.MaxCellsPerOperation ||
            documentId is not { Length: > 0 and <= 256 } || documentId.Any(char.IsWhiteSpace) ||
            savedRevision <= 0 || revisionId == Guid.Empty)
            return null;

        try
        {
            var sheetUid = edits[0].SheetUid;
            var pending = new Dictionary<CellAddress, ExcelCellEdit>();
            foreach (var (uid, edit) in edits)
            {
                ct.ThrowIfCancellationRequested();
                if (uid != sheetUid)
                    return null;
                pending[CellAddress.Parse(edit.Address)] = edit;
            }

            using var view = parent.CreatePrefetchedView();
            var source = new Source(view);
            var budget = new PackageMemoryBudget(limits.MaxSessionBytes);
            using var workbook = await OpenWorkbookAsync(source, limits, budget, ct).ConfigureAwait(false);
            if (workbook.CollaborationCheckpointSheet() is not { } sheetId)
                return null;

            var path = workbook.SheetPath(sheetId);
            await source.WarmAsync(ct, path, ExcelPackage.RelationshipsPath(path)).ConfigureAwait(false);
            if (!workbook.SupportsCollaborationCheckpointTarget(sheetId, sheetUid))
                return null;

            // The worksheet and workbook metadata are already parsed. Warm the same
            // remaining parts as preflight before applying edits or pruning the chain.
            var relationships = workbook.ReadExistingPart(WorkbookRelationships, limits.MaxPartBytes, budget)!.Root!;
            await source.WarmAsync(ct, RelatedPart("sharedStrings"), RelatedPart("calcChain")).ConfigureAwait(false);
            ExcelDocumentPackage.Apply(workbook, [(sheetId, pending.Values)], limits, budget, ct);
            ct.ThrowIfCancellationRequested();
            using var checkpoint = workbook.SaveCollaborationCheckpoint(documentId, savedRevision, revisionId);
            // Consumers of the rewritten ZIP can still read unchanged source records on demand.
            return new CompositePackageStream(parent, checkpoint.Segments.ToArray(), (int)checkpoint.Length,
                checkpoint.ProjectedEntries);

            string RelatedPart(string type)
            {
                var relationship = relationships.Elements(PackageRelationships + "Relationship").SingleOrDefault(element =>
                    (string?)element.Attribute("Type") == OfficeRelationships + type);
                return relationship is null ? "" : ExcelWorkbookPart.ResolvePart(WorkbookPart,
                    (string?)relationship.Attribute("Target") ?? throw new InvalidDataException("A workbook relationship has no target."),
                    (string?)relationship.Attribute("TargetMode"), requirePackageTarget: true);
            }
        }
        catch (Exception error) when (IsUnsupportedContent(error))
        {
            throw new InvalidDataException("The workbook or revision edits use unsupported Excel content.", error);
        }
    }

    private static bool HasIndexedPackage(ChunkMapStream parent, ExcelWorkbookLimits limits) =>
        parent.ZipIndex is { Entries.Length: > 0, MacroPackage: null } index &&
        parent.Length <= limits.MaxPackageBytes && index.TotalExpandedBytes <= limits.MaxExpandedBytes &&
        !index.Entries.Any(entry => OfficePackageView.IsInterleavedPiece(entry.FullName));

    private static async ValueTask<ExcelPackage> OpenWorkbookAsync(Source source, ExcelWorkbookLimits limits,
        PackageMemoryBudget budget, CancellationToken ct)
    {
        await WarmPartsAsync(source, ct, includeDirectory: true,
            [ExcelWorkbookPart.RootRelationships, ExcelWorkbookPart.ContentTypes, WorkbookPart, WorkbookRelationships])
            .ConfigureAwait(false);
        var input = RawOfficeZip.EditorInput.Read((Stream?)source.Edit ?? source.Parent, limits.MaxPackageBytes,
            "The workbook exceeds the Excel package size limit.");
        return new ExcelPackage(input, limits, budget, checkpointOnly: true, ct);
    }

    internal readonly record struct Source(ChunkMapStream Parent, CompositePackageStream? Edit = null)
    {
        internal ValueTask WarmAsync(CancellationToken ct, params string[] paths) =>
            WarmPartsAsync(this, ct, includeDirectory: false, paths);
    }

    private static ValueTask WarmPartsAsync(Source source, CancellationToken ct, bool includeDirectory, string[] paths)
    {
        var view = source.Parent;
        var entries = view.ZipIndex!.Entries;
        var ranges = new List<(long Offset, long Length)>();
        // A compressed edit supplies its own directory and replacement payloads.
        // Only retained entries need data from the parent chunk map.
        if (includeDirectory && source.Edit is null)
        {
            var last = entries[^1];
            long directory = last.LocalHeaderOffset + last.LocalRecordLength;
            ranges.Add((directory, view.Length - directory));
        }
        foreach (var entry in entries)
        {
            ct.ThrowIfCancellationRequested();
            if (entry.CompressedSize > 0 && paths.Contains(entry.FullName, StringComparer.OrdinalIgnoreCase) &&
                (source.Edit is null || source.Edit.ProjectedEntries?.ContainsKey(entry.FullName) == true))
                ranges.Add((entry.LocalHeaderOffset + entry.LocalHeaderLength, entry.CompressedSize));
        }

        // A payload may share a stored element with other chunks. Count each
        // physical element once so a warm-up cannot evict its own working set.
        var map = view.ChunkMap;
        long remaining = view.CacheBudgetBytes;
        var handles = new HashSet<string>(StringComparer.Ordinal);
        foreach (var (offset, length) in ranges)
        {
            for (int i = map.FindSliceIndex(offset); i >= 0 && i < map.Slices.Length &&
                map.Slices[i].StartOffset < offset + length; i++)
            {
                ct.ThrowIfCancellationRequested();
                var handle = map.Slices[i].ElementHandle;
                if (!handles.Add(handle.Key))
                    continue;
                remaining -= handle.Length;
                if (remaining < 0)
                    throw new InvalidDataException("The Excel checkpoint records exceed the chunk cache budget.");
            }
        }
        return view.WarmRangesAsync(ranges, ct);
    }

    private static bool IsUnsupportedContent(Exception error) =>
        error is ArgumentException or FormatException or InvalidOperationException or
            KeyNotFoundException or XmlException or OverflowException;
}
