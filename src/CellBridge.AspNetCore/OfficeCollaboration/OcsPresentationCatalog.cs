using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.Caching.Memory;

namespace CellBridge.AspNetCore;

// Office needs stable presentation IDs before it can join. Check those at discovery
// so an older deck without creation IDs can still use the ordinary file protocol.
internal sealed class OcsPresentationCatalog(StorageProvider provider, OcsBlobBudget scratch) : IDisposable
{
    private enum Rejection { Unsupported, Capacity, InvalidMetadata }

    // One immutable map or permanent rejection per validated ZIP index.
    private readonly MemoryCache cache = new(new MemoryCacheOptions { SizeLimit = 16 * 1024 });

    internal async ValueTask<bool> CanOpenAsync(DocumentHead head, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (head.Package.ZipIndexSha256 is not { } key) return false;
        if (cache.TryGetValue(key, out object? result)) return result is Dictionary<string, string>;
        try
        {
            await using var selection = await provider.OpenSelectedPackageAsync(head, head.Package, ct);
            if (selection is not ChunkMapStream { ZipIndex: { } zip } chunks) return false;
            await GetAsync(head, chunks, zip, ct);
            return true;
        }
        catch (Exception ex) when (ex is InvalidDataException or OcsCapacityException or OcsUnsupportedException)
        {
            ct.ThrowIfCancellationRequested();
            return false;
        }
    }

    internal async ValueTask<IReadOnlyDictionary<string, string>> GetAsync(DocumentHead head,
        ChunkMapStream chunks, ValidatedZipIndex zip, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        string key = head.Package.ZipIndexSha256!;
        if (cache.TryGetValue(key, out object? known))
        {
            if (known is Dictionary<string, string> aliases) return aliases;
            throw known switch
            {
                Rejection.Unsupported => new OcsUnsupportedException(),
                Rejection.Capacity => new OcsCapacityException(),
                _ => new InvalidDataException("Invalid PowerPoint naming metadata."),
            };
        }
        if (zip.Entries.Length > OfficePackageValidation.MaxCollaborationEntries ||
            zip.Entries.Any(e => e.FullName.Length > OfficePackageValidation.MaxCollaborationPartName ||
                OcsPresentation.IsMetadata(e.FullName) && e.UncompressedBytes > OcsPartBuffer.Limit))
        {
            Remember(key, Rejection.Unsupported, 1, ct);
            throw new OcsUnsupportedException();
        }

        var parts = zip.Entries.Where(e => OcsPresentationNames.IsMappingPart(e.FullName)).ToArray();
        if (parts.Sum(e => (long)e.CompressedSize) > OcsBlobBudget.MaxRoomBytes ||
            parts.Sum(e => (long)e.UncompressedBytes) > OcsBlobBudget.MaxExpandedBytes)
        {
            // These fixed limits depend only on the index. Page rents depend on current host load.
            Remember(key, Rejection.Capacity, 1, ct);
            throw new OcsCapacityException();
        }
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
            Dictionary<string, string> aliases;
            try { aliases = OcsPresentationNames.Build(names, Open, ct); }
            catch (InvalidDataException)
            {
                // Mapping uses only the verified parts already buffered above.
                Remember(key, Rejection.InvalidMetadata, 1, ct);
                throw;
            }
            Remember(key, aliases, aliases.Count + 1, ct);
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

    private void Remember(string key, object result, int size, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        cache.Set(key, result, new MemoryCacheEntryOptions { Size = size, SlidingExpiration = TimeSpan.FromMinutes(10) });
    }

    public void Dispose() => cache.Dispose();
}
