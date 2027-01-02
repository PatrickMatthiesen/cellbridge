using System.Buffers;
using System.Text.Json.Serialization;
using CellBridge.Client;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.Caching.Memory;

namespace CellBridge.AspNetCore;

// The native serializer represents an optional value as an array of zero or one elements.
internal sealed record OcsItem(string Key, [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] OcsValue[]? Value);
internal sealed record OcsValue(string BlobReference, long BlobSize,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Attributes);
internal sealed record OcsStoredPart(OcsValue Value, OcsBlob Blob, uint ExpandedBytes);
internal sealed record OcsPackageIndex(DocumentPackage Package, FileChunkMap Map,
    Dictionary<string, (long Offset, long Length)> Ranges)
{
    internal int Weight => checked(1 + Map.Slices.Length + Ranges.Count);
}

internal sealed record OcsManifest(Dictionary<string, OcsValue> Entries, OcsPresentation? Presentation,
    OcsWord? Word = null, OcsPackageIndex? PackageIndex = null) : IDisposable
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
    internal OcsPackageIndex? PackageIndex { get; set; }
    internal List<(string Name, long Length, OcsBlob? Blob, string? Path)> Parts { get; } = [];

    internal void ReleaseParts()
    {
        foreach (var part in Parts) part.Blob?.Dispose();
        Parts.Clear();
        PackageIndex = null;
    }

    public async ValueTask DisposeAsync()
    {
        ReleaseParts();
        if (Source is not null) await Source.DisposeAsync();
    }
}

/// <summary>Serves the original ZIP payload of each part, excluding its local header and descriptor.</summary>
internal sealed class OcsPackage : IDisposable
{
    private enum LegacyPresentationRejection { Unsupported, Capacity, InvalidMetadata }

    private readonly Dictionary<DocumentPackage, ManifestLoad> loading = [];
    private readonly MemoryCache legacyPresentations = new(new MemoryCacheOptions { SizeLimit = 16 * 1024 });

    private readonly StorageProvider provider;
    private readonly OcsBlobBudget budget;
    private readonly OcsBlobBudget discovery;
    private readonly OcsWordCatalog documents;

    public OcsPackage(StorageProvider provider, OcsBlobBudget budget)
        : this(provider, budget, new(capacity: 32 * 1024 * 1024)) { }

    internal OcsPackage(StorageProvider provider, OcsBlobBudget budget, OcsBlobBudget discovery)
    {
        this.provider = provider;
        this.budget = budget;
        // Discovery releases scratch pages before generating a manifest. Allow
        // for pool rounding on a 16 MiB selection without using room or upload pages.
        this.discovery = discovery;
        documents = new(provider, discovery, budget);
    }

    internal ValueTask<bool> CanOpenAsync(DocumentHead head, CancellationToken ct)
    {
        if (head.Path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)) return documents.CanOpenAsync(head, ct);
        if (head.Path.EndsWith(".pptx", StringComparison.OrdinalIgnoreCase))
            return head.Package.OcsPresentationSupported is { } supported
                ? ValueTask.FromResult(supported)
                : CanOpenLegacyPresentationAsync(head, ct);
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

    private async ValueTask<bool> CanOpenLegacyPresentationAsync(DocumentHead head, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (head.Package.ZipIndexSha256 is not { } key) return false;
        if (legacyPresentations.TryGetValue(key, out object? cached)) return cached is Dictionary<string, string>;
        try
        {
            await using var selection = await provider.OpenSelectedPackageAsync(head, head.Package, ct);
            if (selection is not ChunkMapStream { ZipIndex: { } zip } chunks) return false;
            await ReadLegacyPresentationAliasesAsync(head, chunks, zip, ct);
            return true;
        }
        catch (Exception ex) when (ex is InvalidDataException or OcsCapacityException or OcsUnsupportedException)
        {
            ct.ThrowIfCancellationRequested();
            return false;
        }
    }

    public void Dispose()
    {
        legacyPresentations.Dispose();
        documents.Dispose();
    }

    private async ValueTask<Dictionary<string, string>> ReadLegacyPresentationAliasesAsync(
        DocumentHead head, ChunkMapStream chunks, ValidatedZipIndex zip, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        string key = head.Package.ZipIndexSha256!;
        if (legacyPresentations.TryGetValue(key, out object? cached))
        {
            if (cached is Dictionary<string, string> knownAliases) return knownAliases;
            throw cached switch
            {
                LegacyPresentationRejection.Unsupported => new OcsUnsupportedException(),
                LegacyPresentationRejection.Capacity => new OcsCapacityException(),
                _ => new InvalidDataException("Invalid PowerPoint naming metadata."),
            };
        }

        if (zip.Entries.Length > OfficePackageValidation.MaxCollaborationEntries ||
            zip.Entries.Any(e => e.FullName.Length > OfficePackageValidation.MaxCollaborationPartName ||
                OcsPresentationNames.IsPresentationMetadata(e.FullName) &&
                e.UncompressedBytes > OcsPresentationNames.PartUncompressedLimit))
        {
            RememberLegacyPresentation(key, LegacyPresentationRejection.Unsupported, 1, ct);
            throw new OcsUnsupportedException();
        }

        var parts = zip.Entries.Where(e => OcsPresentationNames.IsMappingPart(e.FullName)).ToArray();
        if (parts.Sum(e => (long)e.CompressedSize) > OcsPresentationNames.MappingCompressedLimit ||
            parts.Sum(e => (long)e.UncompressedBytes) > OcsPresentationNames.MappingExpandedLimit)
        {
            RememberLegacyPresentation(key, LegacyPresentationRejection.Capacity, 1, ct);
            throw new OcsCapacityException();
        }

        chunks.PlanBatchReads(parts.Select(PayloadRange).ToArray());
        var data = new Dictionary<string, (OcsBlob Blob, ValidatedZipEntry Entry)>(parts.Length, StringComparer.Ordinal);
        try
        {
            foreach (var part in parts)
            {
                ct.ThrowIfCancellationRequested();
                data.Add(part.FullName, (await OcsPartBuffer.ReadAsync(chunks, part, discovery, ct), part));
            }

            var names = zip.Entries.Select(e => e.FullName).ToHashSet(StringComparer.Ordinal);
            Dictionary<string, string> aliases;
            try { aliases = OcsPresentationNames.Build(names, Open, ct); }
            catch (InvalidDataException)
            {
                // The parser uses only buffered package bytes. Storage and page-rent failures can be retried.
                RememberLegacyPresentation(key, LegacyPresentationRejection.InvalidMetadata, 1, ct);
                throw;
            }
            RememberLegacyPresentation(key, aliases, aliases.Count + 1, ct);
            return aliases;
        }
        finally
        {
            foreach (var part in data.Values) part.Blob.Dispose();
        }

        Stream Open(string name)
        {
            var part = data[name];
            return OcsPartBuffer.Open(part.Blob, part.Entry);
        }
    }

    private void RememberLegacyPresentation(string key, object result, int size, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        legacyPresentations.Set(key, result,
            new MemoryCacheEntryOptions { Size = size, SlidingExpiration = TimeSpan.FromMinutes(10) });
    }

    // A peer checkpoint changes only document.xml. The next editor needs
    // that exact source for projection, including edits that undo the save.
    internal async ValueTask<OcsWordSource> ReadWordSourceAsync(DocumentHead head, CancellationToken ct)
    {
        await using var selection = await provider.OpenSelectedPackageAsync(head, head.Package, ct);
        if (selection is not ChunkMapStream chunks) throw new OcsUnsupportedException();
        return await ReadWordSourceAsync(chunks, ct);
    }

    internal async ValueTask<OcsWordSource> ReadWordSourceAsync(ChunkMapStream chunks, CancellationToken ct)
    {
        if (chunks.ZipIndex is not { } zip ||
            zip.Entries.FirstOrDefault(e => e.FullName == OcsWord.DocumentPath) is not { } entry ||
            entry.UncompressedBytes > OcsPartBuffer.Limit)
            throw new OcsUnsupportedException();
        chunks.PlanBatchReads([PayloadRange(entry)]);
        using var blob = await OcsPartBuffer.ReadAsync(chunks, entry, budget, ct);
        using var input = OcsPartBuffer.Open(blob, entry);
        return new(OcsWordXml.Read(input, ct),
            CompressedPackageEdit.GetReplacementBudget(zip, entry, provider.Limits.MaxDocumentBytes));
    }

    // Reserve a shared read while checking the room. Start I/O only after
    // releasing the room lock. Each caller reauthorizes before selection.
    internal ManifestLoad AcquireManifest(DocumentHead head)
    {
        lock (loading)
        {
            if (!loading.TryGetValue(head.Package, out var load))
                loading.Add(head.Package, load = new(this, head));
            load.Users++;
            return load;
        }
    }

    internal sealed class ManifestLoad
    {
        private readonly OcsPackage owner;
        private readonly CancellationTokenSource stop = new();
        private readonly Lazy<Task<OcsManifest>> read;
        internal DocumentPackage Package { get; }
        internal int Users;

        internal ManifestLoad(OcsPackage owner, DocumentHead head)
        {
            this.owner = owner;
            Package = head.Package;
            read = new(() => owner.ReadManifestAsync(head, stop.Token).AsTask());
        }

        internal Task WaitAsync(CancellationToken ct) => read.Value.WaitAsync(ct);

        // A retry can install another manifest after the first room view was
        // cleared. Keep the source owned by the load and share immutable pages.
        internal OcsManifest CopyManifest()
        {
            var source = read.Value.GetAwaiter().GetResult();
            return source.Word?.CopyManifest() ??
                new(new(source.Entries, StringComparer.Ordinal), source.Presentation?.Copy(),
                    PackageIndex: source.PackageIndex);
        }

        internal async ValueTask ReleaseAsync()
        {
            lock (owner.loading)
            {
                if (--Users != 0) return;
                owner.loading.Remove(Package);
            }
            using (stop)
            {
                if (!read.IsValueCreated) return;
                var task = read.Value;
                if (!task.IsCompleted) await stop.CancelAsync();
                // A canceled waiter can leave just before the read completes.
                // Observe the outcome and release any pages it produced.
                await ((Task)task).ConfigureAwait(ConfigureAwaitOptions.SuppressThrowing);
                if (task.IsCompletedSuccessfully) task.Result.Dispose();
            }
        }
    }

    internal async ValueTask<OcsManifest> ReadManifestAsync(DocumentHead head, CancellationToken ct)
    {
        if (head.Path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))
            return await documents.OpenAsync(head, ct);

        bool slides = head.Path.EndsWith(".pptx", StringComparison.OrdinalIgnoreCase);
        if (slides && head.Package.OcsPresentationSupported == false) throw new OcsUnsupportedException();

        await using var source = await provider.OpenSelectedPackageAsync(head, head.Package, ct);
        if (source is not ChunkMapStream { ZipIndex: { } zip } chunks)
            throw new OcsUnsupportedException();

        Dictionary<string, string>? aliases = null;
        if (slides)
        {
            aliases = zip.HasVerifiedPresentationAliases(head.Package)
                ? zip.ToPresentationAliasDictionary()
                : await ReadLegacyPresentationAliasesAsync(head, chunks, zip, ct);
        }
        if (zip.Entries.Length > OfficePackageValidation.MaxCollaborationEntries) throw new OcsUnsupportedException();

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
        var packageIndex = CreatePackageIndex(chunks, zip);
        var presentation = aliases is null ? null : await OcsPresentation.CreateAsync(chunks, zip, entries, aliases, budget, ct);
        return new(entries, presentation, PackageIndex: packageIndex);
    }

    private static OcsPackageIndex CreatePackageIndex(ChunkMapStream chunks, ValidatedZipIndex zip) =>
        new(chunks.Package!, chunks.ChunkMap,
            zip.Entries.ToDictionary(e => e.FullName, PayloadRange, StringComparer.Ordinal));

    private async ValueTask<OcsPackageIndex> ReadIndexAsync(DocumentHead head, CancellationToken ct)
    {
        // A peer may have patched the manifest without opening this version.
        await using var selection = await provider.OpenSelectedPackageAsync(head, head.Package, ct);
        if (selection is not ChunkMapStream { ZipIndex: { } zip } chunks ||
            zip.Entries.Length > OfficePackageValidation.MaxCollaborationEntries ||
            zip.Entries.Any(e => e.FullName.Length > OfficePackageValidation.MaxCollaborationPartName))
            throw new OcsUnsupportedException();
        return CreatePackageIndex(chunks, zip);
    }

    // Capture only the selected names and pages while the room is stable.
    // Opening the immutable package and streaming the reply never need the room.
    internal static OcsReply Select(OcsRoom room, List<OcsItem> items, OcsBlobOptions options, object control,
        CancellationToken ct)
    {
        if (items.Count == 0 || options.NoBlobs) return new(200, control);
        var lease = new OcsReadLease();
        bool transferred = false;
        try
        {
            var sent = new HashSet<string>(StringComparer.Ordinal);
            bool usesPackageIndex = false;
            foreach (var item in items)
            {
                ct.ThrowIfCancellationRequested();
                if (item.Value is not [var value] || !options.Include(item.Key, value) || !sent.Add(value.BlobReference))
                    continue;

                var name = OcsFrameCodec.BlobReferenceToFrameName(value.BlobReference);
                var part = room.Alternate.GetValueOrDefault(item.Key) ?? room.Presentation?.GetOverride(item.Key)
                    ?? room.Word?.GetOverride(item.Key);
                if (part is not null)
                {
                    lease.Parts.Add((name, part.Blob.Length, part.Blob.Retain(), null));
                    continue;
                }

                // Every Word value comes from the binary session or its generated ZIP.
                if (room.Word is not null) return new(409);
                var path = room.Presentation?.HostName(item.Key) ?? item.Key[5..];
                lease.Parts.Add((name, value.BlobSize, null, path));
                usesPackageIndex = true;
            }
            if (usesPackageIndex) lease.PackageIndex = room.TakePackageIndex();
            transferred = true;
            return new(200, control) { Lease = lease };
        }
        finally
        {
            if (!transferred) lease.ReleaseParts();
        }
    }

    internal async ValueTask<OcsReply> OpenAsync(OcsReply reply, DocumentHead head, CancellationToken ct,
        Action<OcsPackageIndex>? onIndexLoaded = null)
    {
        if (reply.Lease is not { } lease) return reply;
        bool transferred = false;
        try
        {
            var blobs = new List<OcsBlobSource>(lease.Parts.Count);
            OcsPackageIndex? index = null;
            List<(long Offset, long Length)>? selected = null;
            foreach (var (name, length, blob, path) in lease.Parts)
            {
                ct.ThrowIfCancellationRequested();
                if (blob is not null)
                {
                    blobs.Add(new(name, length, _ => ValueTask.FromResult(blob.OpenRead())));
                    continue;
                }
                if (index is null)
                {
                    if (lease.PackageIndex is { } known && known.Package == head.Package &&
                        known.Package.ResourceId == head.ResourceId &&
                        known.Package.LifecycleGeneration == head.LifecycleGeneration)
                        index = known;
                    else
                    {
                        index = await ReadIndexAsync(head, ct);
                        onIndexLoaded?.Invoke(index);
                    }
                    lease.Source = new ChunkMapStream(index.Map, provider.Content, provider.Limits.MaxObjectBytes);
                    if (provider.Content is IContentBatchReader) selected = [];
                }
                if (!index.Ranges.TryGetValue(path!, out var range) || range.Length != length) return new(409);
                selected?.Add(range);
                blobs.Add(new(name, length, _ => ValueTask.FromResult<Stream>(
                    new OfficePackageValidation.BoundedSubStream(lease.Source!, range.Offset, range.Length))));
            }
            if (selected is not null) ((ChunkMapStream)lease.Source!).PlanBatchReads(selected);
            transferred = true;
            return reply with { Blobs = blobs };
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
