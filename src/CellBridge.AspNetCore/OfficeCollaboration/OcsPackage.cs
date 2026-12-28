using System.Buffers;
using System.Collections.Immutable;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json.Serialization;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.Extensions.Caching.Memory;

namespace CellBridge.AspNetCore;

// The native serializer represents an optional value as an array of zero or one elements.
internal sealed record OcsItem(string Key, [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] OcsValue[]? Value);
internal sealed record OcsValue(string BlobReference, long BlobSize, string Attributes);
internal sealed record OcsLogBlob(OcsValue Value, OcsBlob Blob);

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
internal sealed class OcsPackage(StorageProvider provider, IDataProtectionProvider protection) : IDisposable
{
    private const int MaxEntries = 4094;
    private const int IdLength = 24;
    private const int IdsPerBlock = 256;
    private readonly MemoryCache identifiers = new(new MemoryCacheOptions { SizeLimit = 65536 });

    // A public ZIP checksum or expanded digest cannot identify the original compressed bytes.
    // These content-addressed chunk slices are identical when an edit merely moves the record.
    private readonly record struct PayloadKey(int Header, long Length, ImmutableArray<ValidatedChunkSlice> Slices)
    {
        public bool Equals(PayloadKey other) => Header == other.Header && Length == other.Length &&
            Slices.AsSpan().SequenceEqual(other.Slices.AsSpan());
        public override int GetHashCode() => HashCode.Combine(Header, Length, Slices.Length, Slices[0]);
    }

    private void Remember(ValidatedZipEntry entry, string reference)
    {
        var key = new PayloadKey(entry.LocalHeaderLength, entry.CompressedSize, entry.LocalRecordSlices);
        identifiers.Set(key, reference, new MemoryCacheEntryOptions { Size = entry.LocalRecordSlices.Length });
    }

    // The compressed IDs are a cache. They never change the package or canonical index digest.
    // Protect blocks separately so restoring a large directory stays below the large object heap.
    internal ImmutableArray<string>? BuildProtectedIndex(ValidatedZipIndex index, ValidatedZipIndex? parent,
        IReadOnlyList<string?> verified)
    {
        if (index.Entries.Length > MaxEntries) return null;
        var blocks = ImmutableArray.CreateBuilder<string>(BlockCount(index));
        var block = new StringBuilder(Math.Min(IdsPerBlock, index.Entries.Length) * IdLength);
        for (int i = 0; i < index.Entries.Length; i++)
        {
            var entry = index.Entries[i];
            var id = verified[i];
            if (id is not null) Remember(entry, id);
            else
            {
                var key = new PayloadKey(entry.LocalHeaderLength, entry.CompressedSize, entry.LocalRecordSlices);
                if (!identifiers.TryGetValue(key, out id) && parent is not null)
                {
                    RestoreIdentifiers(parent);
                    parent = null;
                    identifiers.TryGetValue(key, out id);
                }
                if (id is null) return null;
            }
            block.Append(id);
            if ((i + 1) % IdsPerBlock == 0 || i + 1 == index.Entries.Length)
            {
                try { blocks.Add(BlockProtector(index, blocks.Count).Protect(block.ToString())); }
                catch (CryptographicException) { return null; }
                block.Clear();
            }
        }
        return blocks.MoveToImmutable();
    }

    private static int BlockCount(ValidatedZipIndex index) => (index.Entries.Length + IdsPerBlock - 1) / IdsPerBlock;

    private IDataProtector BlockProtector(ValidatedZipIndex index, int block) =>
        protection.CreateProtector("CellBridge.OfficeCollaboration.ZipIds.v1", index.PackageDigest,
            block.ToString(CultureInfo.InvariantCulture));

    private void RestoreIdentifiers(ValidatedZipIndex index)
    {
        if (index.Entries.Length > MaxEntries || index.ProtectedCollaborationIds is not { IsDefault: false } blocks ||
            blocks.Length != BlockCount(index)) return;
        for (int i = 0; i < blocks.Length; i++)
        {
            if (blocks[i] is not { Length: > 0 and <= 16384 } data) continue;
            int offset = i * IdsPerBlock;
            int count = Math.Min(IdsPerBlock, index.Entries.Length - offset);
            string block;
            try { block = BlockProtector(index, i).Unprotect(data); }
            catch (CryptographicException) { continue; }
            if (block.Length != count * IdLength) continue;
            for (int j = 0; j < count; j++)
                Remember(index.Entries[offset + j], block.Substring(j * IdLength, IdLength));
        }
    }

    internal async ValueTask InitializeAsync(OcsRoom room, DocumentHead head, CancellationToken ct)
    {
        if (room.Main.Count != 0) return;
        room.Main = await ReadManifestAsync(head, ct);
    }

    internal async ValueTask<Dictionary<string, OcsValue>> ReadManifestAsync(DocumentHead head, CancellationToken ct)
    {
        await using var source = await provider.OpenSelectedPackageAsync(head, head.Package, ct);
        if (source is not ChunkMapStream { ZipIndex: { } zip } chunks || zip.Entries.Length > MaxEntries)
            throw new OcsUnsupportedException();

        var entries = new Dictionary<string, OcsValue>(zip.Entries.Length, StringComparer.Ordinal);
        var digests = new Dictionary<string, string>(StringComparer.Ordinal);
        var known = new string?[zip.Entries.Length];
        List<(long Offset, long Length)>? missing = null;
        bool restored = false;
        for (int i = 0; i < zip.Entries.Length; i++)
        {
            ct.ThrowIfCancellationRequested();
            var entry = zip.Entries[i];
            if (entry.FullName.Length > 512) throw new OcsUnsupportedException();
            var key = new PayloadKey(entry.LocalHeaderLength, entry.CompressedSize, entry.LocalRecordSlices);
            if (!identifiers.TryGetValue(key, out string? id) && !restored)
            {
                RestoreIdentifiers(zip);
                restored = true;
                identifiers.TryGetValue(key, out id);
            }
            known[i] = id;
            if (id is null && provider.Content is IContentBatchReader)
                (missing ??= []).Add(PayloadRange(entry));
        }
        if (missing is not null) chunks.PlanBatchReads(missing);
        for (int i = 0; i < zip.Entries.Length; i++)
        {
            ct.ThrowIfCancellationRequested();
            var entry = zip.Entries[i];
            var id = known[i];
            if (id is null)
            {
                id = await ComputeIdAsync(source, entry, ct);
                Remember(entry, id);
            }
            if (!digests.TryAdd(id, entry.UncompressedSha256) && digests[id] != entry.UncompressedSha256)
                throw new InvalidDataException("Ambiguous OCS part identifier.");
            var attributes = new OcsZipAttributes(entry.CompressionMethod, entry.Crc32,
                checked((uint)entry.UncompressedBytes), checked((uint)entry.CompressedSize));
            entries.Add("main/" + entry.FullName, new(id, entry.CompressedSize, attributes.Encode()));
        }
        return entries;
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
                if (room.Alternate.TryGetValue(item.Key, out var log))
                {
                    lease.Retained.Add(log.Blob.Retain());
                    blobs.Add(new(name, log.Blob.Length, _ => ValueTask.FromResult(log.Blob.OpenRead())));
                    continue;
                }

                if (index is null)
                {
                    lease.Source = await provider.OpenSelectedPackageAsync(head, head.Package, ct);
                    if (lease.Source is not ChunkMapStream { ZipIndex: { } zip }) return new(409);
                    index = zip.Entries.ToDictionary(e => "main/" + e.FullName, StringComparer.Ordinal);
                    if (provider.Content is IContentBatchReader) selected = [];
                }
                if (!index.TryGetValue(item.Key, out var entry) || entry.CompressedSize != value.BlobSize)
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

    private static (long Offset, long Length) PayloadRange(ValidatedZipEntry entry) =>
        (entry.LocalHeaderOffset + entry.LocalHeaderLength, entry.CompressedSize);

    private static Stream OpenPart(Stream package, ValidatedZipEntry entry) =>
        new OfficePackageValidation.BoundedSubStream(package,
            entry.LocalHeaderOffset + entry.LocalHeaderLength, entry.CompressedSize);

    internal async ValueTask<OcsWorkbookRevision?> ReadWorkbookRevisionAsync(DocumentHead head, CancellationToken ct)
    {
        await using var selection = await provider.OpenSelectedPackageAsync(head, head.Package, ct);
        if (selection is not ChunkMapStream { ZipIndex: { } zip } source ||
            zip.Entries.FirstOrDefault(e => e.FullName == "xl/workbook.xml") is not { } entry ||
            entry.CompressedSize > 1024 * 1024 || entry.UncompressedBytes > 1024 * 1024)
            throw new OcsUnsupportedException();
        using var view = source.CreatePrefetchedView();
        await view.WarmRangesAsync([(entry.LocalHeaderOffset + entry.LocalHeaderLength, entry.CompressedSize)], ct);
        var attributes = new OcsZipAttributes(entry.CompressionMethod, entry.Crc32,
            (uint)entry.UncompressedBytes, (uint)entry.CompressedSize);
        return OcsExcelLog.ReadWorkbookRevision(new(attributes, () => OpenPart(view, entry)), ct);
    }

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

    public void Dispose() => identifiers.Dispose();
}
