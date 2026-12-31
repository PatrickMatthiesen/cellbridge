using System.Buffers.Binary;
using System.Xml;
using CellBridge.Client;
using CellBridge.FssHttpB.OfficeCollaboration;
using CellBridge.Storage.Abstractions;
using Microsoft.Extensions.Caching.Memory;

namespace CellBridge.AspNetCore;

// A DOCX can be edited over MS-FSSHTTP even when the binary collaboration
// format cannot describe its content. Decide before advertising OCS.
internal sealed class OcsWordCatalog(StorageProvider provider, OcsBlobBudget scratch, OcsBlobBudget budget,
    TimeProvider? clock = null) : IDisposable
{
    private const int MaxPreparedDocuments = 16;
    private const int MaxPreparedBytes = 4 * 1024 * 1024;
    // Desktop Word can wait about 30 seconds between discovery and joining.
    private static readonly TimeSpan PreparedLifetime = TimeSpan.FromMinutes(1);
    private readonly MemoryCache eligibility = new(new MemoryCacheOptions { SizeLimit = 1024 });
    private readonly Dictionary<DocumentPackage, PreparedDocument> prepared = [];
    private readonly TimeProvider time = clock ?? TimeProvider.System;
    private readonly object gate = new();
    private int preparedBytes;
    private bool disposed;

    private enum Eligibility { Supported, Unsupported }

    private sealed record PreparedDocument(OcsWordSource Source, OcsWordDocument Document,
        OcsWordBinaryWriter.WritePrepared Write, int Bytes, long Timestamp);

    internal async ValueTask<bool> CanOpenAsync(DocumentHead head, CancellationToken ct)
    {
        var package = SelectPackage(head);
        lock (gate)
        {
            CheckActive(ct);
            if (package.ZipIndexSha256 is not { } index ||
                eligibility.TryGetValue(index, out Eligibility rejection) && rejection == Eligibility.Unsupported)
                return false;
            if (eligibility.TryGetValue(package, out Eligibility result)) return result == Eligibility.Supported;
        }

        try
        {
            var input = await ReadAsync(head, ct);
            lock (gate)
            {
                CheckActive(ct);
                Remember(package, Eligibility.Supported);
                RememberDocument(package, input);
            }
            return true;
        }
        catch (Exception ex) when (IsUnsupported(ex) || ex is OcsCapacityException)
        {
            ct.ThrowIfCancellationRequested();
            return false;
        }
    }

    internal async ValueTask<OcsManifest> OpenAsync(DocumentHead head, CancellationToken ct)
    {
        var package = SelectPackage(head);
        PreparedDocument? input;
        lock (gate)
        {
            CheckActive(ct);
            if (prepared.Remove(package, out input))
            {
                preparedBytes -= input.Bytes;
                if (time.GetElapsedTime(input.Timestamp) >= PreparedLifetime) input = null;
            }
        }
        if (input is null)
        {
            input = await ReadAsync(head, ct);
            lock (gate)
            {
                CheckActive(ct);
                Remember(package, Eligibility.Supported);
            }
        }
        // Only a room opener rents output pages. Neither the catalog lock nor
        // the committed room view is held while writing streams.
        return OcsWord.CreateManifest(input.Source, input.Document, input.Write, budget, ct);
    }

    private async ValueTask<PreparedDocument> ReadAsync(DocumentHead head, CancellationToken ct)
    {
        var data = new Dictionary<string, (OcsBlob Blob, ValidatedZipEntry Entry)>(StringComparer.Ordinal);
        try
        {
            ValidatedZipIndex zip;
            await using (var selection = await provider.OpenSelectedPackageAsync(head, head.Package, ct))
            {
                if (selection is not ChunkMapStream { ZipIndex: { } index } chunks) throw new OcsUnsupportedException();
                zip = index;
                if (zip.Entries.Length > OfficePackageValidation.MaxCollaborationEntries ||
                    zip.Entries.Any(e => !OcsWord.IsPackagePart(e.FullName)))
                {
                    RememberUnsupported(head.Package, ct);
                    throw new OcsUnsupportedException();
                }
                var parts = zip.Entries.Where(e => e.FullName is OcsWord.DocumentPath or "word/settings.xml" or
                    "word/styles.xml" or "word/theme/theme1.xml").ToArray();
                if (parts.Any(e => e.UncompressedBytes > OcsPartBuffer.Limit) ||
                    parts.Sum(e => (long)e.CompressedSize) > OcsBlobBudget.MaxRoomBytes)
                {
                    RememberUnsupported(head.Package, ct);
                    throw new OcsUnsupportedException();
                }

                chunks.PlanBatchReads(parts.Select(OcsPackage.PayloadRange).ToArray());
                foreach (var part in parts)
                {
                    ct.ThrowIfCancellationRequested();
                    data.Add(part.FullName, (await OcsPartBuffer.ReadAsync(chunks, part, scratch, ct), part));
                }
            }

            // After storage reads finish, these failures describe the package itself.
            try { return Parse(zip); }
            catch (Exception ex) when (IsUnsupported(ex))
            {
                RememberUnsupported(head.Package, ct);
                throw;
            }
        }
        finally
        {
            foreach (var part in data.Values) part.Blob.Dispose();
        }

        PreparedDocument Parse(ValidatedZipIndex zip)
        {
            using var source = Open(OcsWord.DocumentPath) ?? throw new OcsUnsupportedException();
            var xml = OcsWordXml.Read(source, ct);
            using var settings = Open("word/settings.xml");
            using var styles = Open("word/styles.xml");
            using var theme = Open("word/theme/theme1.xml");
            var (defaults, documentId) = OcsWordDefaultsXml.Read(settings, styles, theme, ct);
            // A package can omit w14:docId. Use the same ID on all hosts and
            // after a checkpoint even when every character has changed.
            if (documentId == 0)
            {
                Span<byte> id = stackalloc byte[16];
                head.ResourceId.TryWriteBytes(id);
                documentId = Math.Max(1u, BinaryPrimitives.ReadUInt32LittleEndian(id) & int.MaxValue);
            }
            var document = xml.Document with { Defaults = defaults, DocumentId = documentId };
            var write = OcsWordBinaryWriter.Prepare(document, ct);
            int bytes = data.Values.Sum(p => checked((int)p.Entry.UncompressedBytes));
            var replacementBudget = CompressedPackageEdit.GetReplacementBudget(zip, data[OcsWord.DocumentPath].Entry,
                provider.Limits.MaxDocumentBytes);
            return new(new(xml, replacementBudget), document, write, bytes, time.GetTimestamp());
        }

        Stream? Open(string name) =>
            data.TryGetValue(name, out var part) ? OcsPartBuffer.Open(part.Blob, part.Entry) : null;
    }

    private static DocumentPackage SelectPackage(DocumentHead head)
    {
        var package = head.Package;
        if (package.ResourceId != head.ResourceId || package.LifecycleGeneration != head.LifecycleGeneration)
            throw new StorageCorruptionException("The selected package belongs to another document incarnation.");
        return package;
    }

    private static bool IsUnsupported(Exception ex) => ex is InvalidDataException or XmlException or OcsUnsupportedException;

    private void CheckActive(CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        ObjectDisposedException.ThrowIf(disposed, this);
    }

    private void RememberUnsupported(DocumentPackage package, CancellationToken ct)
    {
        lock (gate)
        {
            CheckActive(ct);
            if (package.ZipIndexSha256 is { } index) Remember(index, Eligibility.Unsupported);
        }
    }

    private void Remember(object key, Eligibility result) =>
        eligibility.Set(key, result, new MemoryCacheEntryOptions { Size = 1, SlidingExpiration = TimeSpan.FromMinutes(10) });

    // Bound the number of parsed models and the total size of their source
    // XML. No input or output blob pages stay in the discovery cache.
    private void RememberDocument(DocumentPackage package, PreparedDocument input)
    {
        if (input.Bytes > MaxPreparedBytes) return;
        // A concurrent preparation can finish after the cached input expires.
        if (prepared.Remove(package, out var previous)) preparedBytes -= previous.Bytes;
        var now = time.GetTimestamp();
        while (prepared.Count != 0)
        {
            var oldest = prepared.MinBy(pair => pair.Value.Timestamp);
            if (time.GetElapsedTime(oldest.Value.Timestamp, now) < PreparedLifetime &&
                prepared.Count < MaxPreparedDocuments && preparedBytes <= MaxPreparedBytes - input.Bytes) break;
            prepared.Remove(oldest.Key);
            preparedBytes -= oldest.Value.Bytes;
        }
        prepared.Add(package, input);
        preparedBytes += input.Bytes;
    }

    public void Dispose()
    {
        lock (gate)
        {
            if (disposed) return;
            disposed = true;
            eligibility.Dispose();
            prepared.Clear();
            preparedBytes = 0;
        }
    }
}
