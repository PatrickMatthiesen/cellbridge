using System.Buffers;
using System.Text.Json.Serialization;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;

namespace CellBridge.AspNetCore;

// The native serializer represents an optional value as an array of zero or one elements.
internal sealed record OcsItem(string Key, [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] OcsValue[]? Value);
internal sealed record OcsValue(string BlobReference, long BlobSize,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Attributes);
internal sealed record OcsStoredPart(OcsValue Value, OcsBlob Blob, uint ExpandedBytes);

internal sealed record OcsManifest(Dictionary<string, OcsValue> Entries, OcsPresentation? Presentation,
    OcsWord? Word = null) : IDisposable
{
    public void Dispose()
    {
        Presentation?.Dispose();
        Word?.Dispose();
    }
}

/// <summary>Holds the immutable package cursor and any room pages until response delivery finishes.</summary>
internal sealed class OcsReadLease : IAsyncDisposable
{
    internal Stream? Source { get; set; }
    internal List<OcsBlob> Retained { get; } = [];

    public async ValueTask DisposeAsync()
    {
        foreach (var blob in Retained) blob.Dispose();
        if (Source is not null) await Source.DisposeAsync();
    }
}

/// <summary>Serves the original ZIP payload of each part, excluding its local header and descriptor.</summary>
internal sealed class OcsPackage : IDisposable
{
    private readonly StorageProvider provider;
    private readonly OcsBlobBudget budget;
    private readonly OcsPresentationCatalog presentations;
    private readonly OcsWordCatalog documents;

    public OcsPackage(StorageProvider provider, OcsBlobBudget budget)
        : this(provider, budget, new(capacity: 32 * 1024 * 1024)) { }

    internal OcsPackage(StorageProvider provider, OcsBlobBudget budget, OcsBlobBudget discovery)
    {
        this.provider = provider;
        this.budget = budget;
        // Both catalogs release scratch pages before generating a manifest. Allow
        // for pool rounding on a 16 MiB selection without using room or upload pages.
        presentations = new(provider, discovery);
        documents = new(provider, discovery, budget);
    }

    internal ValueTask<bool> CanOpenAsync(DocumentHead head, CancellationToken ct)
    {
        if (head.Path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)) return documents.CanOpenAsync(head, ct);
        if (head.Path.EndsWith(".pptx", StringComparison.OrdinalIgnoreCase)) return presentations.CanOpenAsync(head, ct);
        // A new package gets collaboration IDs only if its directory fits the
        // wire limits. Older packages need a metadata check before discovery.
        return head.Package.ZipCollaborationIdsSha256 is not null ? ValueTask.FromResult(true) :
            CanOpenWorkbookAsync(head, ct);
    }

    private async ValueTask<bool> CanOpenWorkbookAsync(DocumentHead head, CancellationToken ct)
    {
        var zip = await provider.Documents.ReadPackageIndexAsync(head.ResourceId, head.LifecycleGeneration,
            head.Package.PackageDigest, ct);
        if (zip is null || zip.Entries.Length > OfficePackageValidation.MaxCollaborationEntries ||
            zip.Entries.Any(e => e.FullName.Length > OfficePackageValidation.MaxCollaborationPartName)) return false;
        zip.ValidateFor(head.Package, provider.Limits.MaxDocumentBytes);
        return true;
    }

    public void Dispose()
    {
        presentations.Dispose();
        documents.Dispose();
    }

    internal async ValueTask<OcsManifest> ReadManifestAsync(DocumentHead head, CancellationToken ct)
    {
        await using var source = await provider.OpenSelectedPackageAsync(head, head.Package, ct);
        if (source is not ChunkMapStream { ZipIndex: { } zip } chunks ||
            zip.Entries.Length > OfficePackageValidation.MaxCollaborationEntries)
            throw new OcsUnsupportedException();

        if (head.Path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))
            return await documents.OpenAsync(head.ResourceId, chunks, zip, ct);

        bool slides = head.Path.EndsWith(".pptx", StringComparison.OrdinalIgnoreCase);
        string prefix = slides ? "" : "main/";
        var entries = new Dictionary<string, OcsValue>(zip.Entries.Length, StringComparer.Ordinal);
        var digests = new Dictionary<string, string>(StringComparer.Ordinal);
        bool useStoredIds = zip.HasVerifiedCollaborationIds(head.Package);
        bool batchReads = provider.Content is IContentBatchReader;
        List<(long Offset, long Length)>? missing = null;
        foreach (var entry in zip.Entries)
        {
            ct.ThrowIfCancellationRequested();
            if (entry.FullName.Length > OfficePackageValidation.MaxCollaborationPartName) throw new OcsUnsupportedException();
            if (batchReads && (!useStoredIds || entry.CollaborationBlobId is null))
                (missing ??= []).Add(PayloadRange(entry));
        }
        if (missing is not null) chunks.PlanBatchReads(missing);
        foreach (var entry in zip.Entries)
        {
            ct.ThrowIfCancellationRequested();
            var id = (useStoredIds ? entry.CollaborationBlobId : null) ?? await ComputeIdAsync(source, entry, ct);
            if (!digests.TryAdd(id, entry.UncompressedSha256) && digests[id] != entry.UncompressedSha256)
                throw new InvalidDataException("Ambiguous OCS part identifier.");
            var attributes = new OcsZipAttributes(entry.CompressionMethod, entry.Crc32,
                checked((uint)entry.UncompressedBytes), checked((uint)entry.CompressedSize));
            entries.Add(prefix + entry.FullName, new(id, entry.CompressedSize, attributes.Encode()));
        }
        OcsPresentation? presentation = null;
        if (slides)
        {
            var aliases = await presentations.GetAsync(head, chunks, zip, ct);
            presentation = await OcsPresentation.CreateAsync(chunks, zip, entries, aliases, budget, ct);
        }
        return new(entries, presentation);
    }

    internal async ValueTask<OcsReply> ReadAsync(OcsRoom room, DocumentHead head, List<OcsItem> items,
        OcsBlobOptions options, object control, CancellationToken ct, HashSet<string>? requested = null)
    {
        var lease = new OcsReadLease();
        bool transferred = false;
        try
        {
            var blobs = new List<OcsBlobSource>();
            var sent = new HashSet<string>(StringComparer.Ordinal);
            Dictionary<string, ValidatedZipEntry>? index = null;
            List<(long Offset, long Length)>? selected = null;
            foreach (var item in items)
            {
                ct.ThrowIfCancellationRequested();
                if (item.Value is not [var value] || !options.Include(item.Key, value) ||
                    requested is not null && !requested.Contains(value.BlobReference) || !sent.Add(value.BlobReference))
                    continue;

                var name = OcsFrameCodec.BlobReferenceToFrameName(value.BlobReference);
                var part = room.Alternate.GetValueOrDefault(item.Key) ?? room.Presentation?.GetOverride(item.Key)
                    ?? room.Word?.GetOverride(item.Key);
                if (part is not null)
                {
                    lease.Retained.Add(part.Blob.Retain());
                    blobs.Add(new(name, part.Blob.Length, _ => ValueTask.FromResult(part.Blob.OpenRead())));
                    continue;
                }

                // Every Word value comes from the binary session or its generated ZIP.
                if (room.Word is not null) return new(409);
                if (index is null)
                {
                    lease.Source = await provider.OpenSelectedPackageAsync(head, head.Package, ct);
                    if (lease.Source is not ChunkMapStream { ZipIndex: { } zip }) return new(409);
                    index = zip.Entries.ToDictionary(e => e.FullName, StringComparer.Ordinal);
                    if (provider.Content is IContentBatchReader) selected = [];
                }
                var path = room.Presentation?.HostName(item.Key) ?? item.Key[5..];
                if (!index.TryGetValue(path, out var entry) || entry.CompressedSize != value.BlobSize)
                    return new(409);
                selected?.Add(PayloadRange(entry));
                blobs.Add(new(name, entry.CompressedSize, _ => ValueTask.FromResult(OpenPart(lease.Source!, entry))));
            }
            if (requested is not null && !sent.SetEquals(requested)) return new(400) { FailureReason = "BlobsMissing" };
            if (selected is not null) ((ChunkMapStream)lease.Source!).PlanBatchReads(selected);
            transferred = true;
            return new(200, control) { Blobs = blobs, Lease = lease };
        }
        finally
        {
            if (!transferred) await lease.DisposeAsync();
        }
    }

    internal static (long Offset, long Length) PayloadRange(ValidatedZipEntry entry) =>
        (entry.LocalHeaderOffset + entry.LocalHeaderLength, entry.CompressedSize);

    internal static Stream OpenPart(Stream package, ValidatedZipEntry entry) =>
        new OfficePackageValidation.BoundedSubStream(package,
            entry.LocalHeaderOffset + entry.LocalHeaderLength, entry.CompressedSize);

    private static async ValueTask<string> ComputeIdAsync(Stream package, ValidatedZipEntry entry, CancellationToken ct)
    {
        await using var input = OpenPart(package, entry);
        var hash = new OcsBlobHash();
        var buffer = ArrayPool<byte>.Shared.Rent(16 * 1024);
        try
        {
            int n;
            while ((n = await input.ReadAsync(buffer, ct)) > 0) hash.Append(buffer.AsSpan(0, n));
            if (input.Position != entry.CompressedSize) throw new InvalidDataException("Truncated Office part.");
            return hash.Finish();
        }
        finally { ArrayPool<byte>.Shared.Return(buffer, clearArray: true); }
    }
}
