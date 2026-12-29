using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.Caching.Memory;

namespace CellBridge.AspNetCore;

// Office needs stable presentation IDs before it can join. Check those at discovery
// so an older deck without creation IDs can still use the ordinary file protocol.
internal sealed class OcsPresentationCatalog(StorageProvider provider, OcsBlobBudget scratch) : IDisposable
{
    // One immutable map per validated ZIP index. Eviction only causes a rebuild.
    private readonly MemoryCache cache = new(new MemoryCacheOptions { SizeLimit = 16 * 1024 });

    internal async ValueTask<bool> CanOpenAsync(DocumentHead head, CancellationToken ct)
    {
        if (cache.TryGetValue(head.Package.ZipIndexSha256!, out _)) return true;
        try
        {
            await using var selection = await provider.OpenSelectedPackageAsync(head, head.Package, ct);
            if (selection is not ChunkMapStream { ZipIndex: { } zip } chunks) return false;
            await GetAsync(head, chunks, zip, ct);
            return true;
        }
        catch (Exception ex) when (ex is InvalidDataException or OcsCapacityException or OcsUnsupportedException)
        {
            return false;
        }
    }

    internal async ValueTask<IReadOnlyDictionary<string, string>> GetAsync(DocumentHead head,
        ChunkMapStream chunks, ValidatedZipIndex zip, CancellationToken ct)
    {
        string key = head.Package.ZipIndexSha256!;
        if (cache.TryGetValue(key, out Dictionary<string, string>? known) && known is not null) return known;
        if (zip.Entries.Length > OfficePackageValidation.MaxCollaborationEntries ||
            zip.Entries.Any(e => e.FullName.Length > OfficePackageValidation.MaxCollaborationPartName ||
                OcsPresentation.IsMetadata(e.FullName) && e.UncompressedBytes > OcsPartBuffer.Limit))
            throw new OcsUnsupportedException();

        var parts = zip.Entries.Where(e => OcsPresentationNames.IsMappingPart(e.FullName)).ToArray();
        if (parts.Sum(e => (long)e.CompressedSize) > OcsBlobBudget.MaxRoomBytes ||
            parts.Sum(e => (long)e.UncompressedBytes) > OcsBlobBudget.MaxExpandedBytes)
            throw new OcsCapacityException();
        chunks.PlanBatchReads(parts.Select(OcsPackage.PayloadRange).ToArray());
        var data = new Dictionary<string, (OcsBlob Blob, ValidatedZipEntry Entry)>(StringComparer.Ordinal);
        try
        {
            foreach (var part in parts)
            {
                ct.ThrowIfCancellationRequested();
                data.Add(part.FullName, (await OcsPartBuffer.ReadAsync(chunks, part, scratch, ct), part));
            }

            var names = zip.Entries.Select(e => e.FullName).ToHashSet(StringComparer.Ordinal);
            var aliases = OcsPresentationNames.Build(names, Open, ct);
            cache.Set(key, aliases, new MemoryCacheEntryOptions
            {
                Size = aliases.Count + 1,
                SlidingExpiration = TimeSpan.FromMinutes(10),
            });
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

    public void Dispose() => cache.Dispose();
}
